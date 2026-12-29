# frozen_string_literal: true

require "test_helper"
require_relative "support/kitchen_sink_workbook"
require "open3"
require "rbconfig"
require "tempfile"
require_relative "support/excel_rules"

class PublicApiTest < Test::Unit::TestCase
  # --- Read / Write ---

  test "Xlsxrb.read returns a Workbook from a written file" do
    tmp = Tempfile.new(["facade_test", ".xlsx"])
    begin
      cell_a1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Hello")
      cell_b1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 42)
      cell_a2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: true)
      cell_b2 = Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 3.14)

      row1 = Xlsxrb::Elements::Row.new(index: 0, cells: [cell_a1, cell_b1])
      row2 = Xlsxrb::Elements::Row.new(index: 1, cells: [cell_a2, cell_b2])
      ws = Xlsxrb::Elements::Worksheet.new(name: "TestSheet", rows: [row1, row2])
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

      Xlsxrb.write(tmp.path, wb)

      result = Xlsxrb.load(tmp.path)

      assert_instance_of(Xlsxrb::Elements::Workbook, result)
      assert_equal(1, result.sheets.size)
      assert_equal("TestSheet", result.sheets[0].name)
      assert_equal(2, result.sheets[0].rows.size)

      sheet = result.sheet(0)
      assert_equal("Hello", sheet["A1"]&.value)
      assert_equal(42, sheet["B1"]&.value)
      assert_equal(true, sheet["A2"]&.value)
      assert_in_delta(3.14, sheet["B2"]&.value)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.write returns binary string when target is omitted" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "In-Memory")
                                                                     ])
                                         ])
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

    binary = Xlsxrb.write(wb)
    assert_kind_of(String, binary)
    assert(binary.start_with?("PK\x03\x04"))
    assert_equal(Encoding::ASCII_8BIT, binary.encoding)

    # Validate that it can be parsed back
    parsed = Xlsxrb.load(StringIO.new(binary))
    assert_equal(1, parsed.sheets.size)
    assert_equal("In-Memory", parsed.sheet(0)["A1"]&.value)
  end

  test "Xlsxrb.read automatically handles raw binary string" do
    wb = Xlsxrb.build do |b|
      b.sheet("Users") do |s|
        s.row(["Alice", 30])
      end
    end
    binary = Xlsxrb.write(wb)

    parsed = Xlsxrb.load(StringIO.new(binary))
    assert_equal(1, parsed.sheets.size)
    assert_equal("Alice", parsed.sheet("Users")["A1"]&.value)
  end

  test "Xlsxrb.write raises on nil target when two arguments are given" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    ws = Xlsxrb::Elements::Worksheet.new(name: "S")
    wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
    assert_raise(ArgumentError) { Xlsxrb.write(nil, wb) }
  end

  test "Xlsxrb.write raises on non-workbook" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError) { Xlsxrb.write }
    assert_raise(ArgumentError) { Xlsxrb.write("/tmp/test.xlsx", "not a workbook") }
    assert_raise(ArgumentError) { Xlsxrb.write("not a workbook") }
  end

  test "Xlsxrb.write rejects passing both workbook and block" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    wb = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")])
    err1 = assert_raise(ArgumentError) { Xlsxrb.write("out.xlsx", wb) { |w| w.sheet("S") { |s| s.row(["x"]) } } }
    assert_equal("cannot pass both a workbook and a block to Xlsxrb.write", err1.message)

    err2 = assert_raise(ArgumentError) { Xlsxrb.write(wb) { |w| w.sheet("S") { |s| s.row(["x"]) } } }
    assert_equal("cannot pass both a workbook and a block to Xlsxrb.write", err2.message)
  end

  test "Xlsxrb.write validates target in streaming and workbook modes" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    wb = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")])

    err_nil = assert_raise(ArgumentError) { Xlsxrb.write(nil) { |w| w.sheet("S") { |s| s.row(["x"]) } } }
    assert_equal("target is required", err_nil.message)

    [
      -> { Xlsxrb.write(123) { |w| w.sheet("S") { |s| s.row(["x"]) } } },
      -> { Xlsxrb.write(123, password: "secret", encryption_mode: :agile) { |w| w.sheet("S") { |s| s.row(["x"]) } } },
      -> { Xlsxrb.write(123, wb) },
      -> { Xlsxrb.write(123, wb, password: "secret", encryption_mode: :agile) }
    ].each do |fn|
      err = assert_raise(ArgumentError, &fn)
      assert_equal("target must be a file path or writable IO", err.message)
    end
  end

  test "Xlsxrb.write supports Pathname targets and returns the size of the file when a target is given" do
    require "pathname"
    wb = Xlsxrb.build { |b| b.sheet("S") { |s| s.row(["hello"]) } }

    Dir.mktmpdir do |dir|
      stream_path = Pathname.new(dir).join("stream.xlsx")
      stream_enc_path = Pathname.new(dir).join("stream_enc.xlsx")
      wb_path = Pathname.new(dir).join("wb.xlsx")
      wb_enc_path = Pathname.new(dir).join("wb_enc.xlsx")

      size = Xlsxrb.write(stream_path) { |w| w.sheet("S") { |s| s.row(["hello"]) } }
      assert_equal([Integer, stream_path.size], [size.class, size])
      assert_equal([["hello"]], Xlsxrb.load(stream_path).sheet(0).rows.map(&:values))

      size = Xlsxrb.write(stream_enc_path, password: "pw", encryption_mode: :agile) { |w| w.sheet("S") { |s| s.row(["secret"]) } }
      assert_equal([Integer, stream_enc_path.size], [size.class, size])
      assert_equal([["secret"]], Xlsxrb.load(stream_enc_path, password: "pw").sheet(0).rows.map(&:values))

      size = Xlsxrb.write(wb_path, wb)
      assert_equal([Integer, wb_path.size], [size.class, size])
      assert_equal([["hello"]], Xlsxrb.load(wb_path).sheet(0).rows.map(&:values))

      size = Xlsxrb.write(wb_enc_path, wb, password: "pw", encryption_mode: :agile)
      assert_equal([Integer, wb_enc_path.size], [size.class, size])
      assert_equal([["hello"]], Xlsxrb.load(wb_enc_path, password: "pw").sheet(0).rows.map(&:values))
      Xlsxrb.read(wb_enc_path, password: "pw") do |ss|
        assert_equal([["hello"]], ss.each_row_values.to_a)
      end

      # A file that is written again holds the new workbook alone, and its size is returned.
      larger = Xlsxrb.build { |b| b.sheet("S") { |s| 50.times { |i| s.row(["row #{i}", i]) } } }
      assert_operator(Xlsxrb.write(wb_path, larger), :>, size = Xlsxrb.write(wb_path, wb))
      assert_equal(wb_path.size, size)
    end
  end

  test "Xlsxrb.write returns the number of bytes it wrote to an IO, and the bytes themselves without a target" do
    wb = Xlsxrb.build { |b| b.sheet("S") { |s| s.row(["hello"]) } }
    rows = ->(w) { w.sheet("S") { |s| s.row(["hello"]) } }
    # An IO that takes writes alone, so that nothing but the count of the writer gives the size.
    sink = Class.new do
      attr_reader :bytes

      def initialize = @bytes = "".b

      def write(data)
        @bytes << data.b
        nil
      end
    end

    { "a workbook" => ->(io, **options) { Xlsxrb.write(io, wb, **options) },
      "a block" => ->(io, **options) { Xlsxrb.write(io, **options, &rows) } }.each do |form, write|
      io = StringIO.new
      size = write.call(io)
      assert_equal([Integer, io.string.bytesize], [size.class, size], form)
      assert_equal([["hello"]], Xlsxrb.load(StringIO.new(io.string)).sheet(0).rows.map(&:values), form)

      io = StringIO.new
      size = write.call(io, password: "pw")
      assert_equal([Integer, io.string.bytesize], [size.class, size], "#{form} with a password")
      assert_equal([["hello"]], Xlsxrb.load(StringIO.new(io.string), password: "pw").sheet(0).rows.map(&:values), form)

      unseekable = sink.new
      size = write.call(unseekable)
      assert_equal([Integer, unseekable.bytes.bytesize], [size.class, size], "#{form} to an IO that only takes writes")
      assert_equal([["hello"]], Xlsxrb.load(StringIO.new(unseekable.bytes)).sheet(0).rows.map(&:values), form)

      unseekable = sink.new
      size = write.call(unseekable, password: "pw")
      assert_equal([Integer, unseekable.bytes.bytesize], [size.class, size], "#{form} with a password to an IO that only takes writes")

      Tempfile.create(["written", ".xlsx"]) do |file|
        file.binmode
        size = write.call(file)
        file.flush
        assert_equal([size, size], [file.pos, File.size(file.path)], "#{form} to a File")
      end
    end

    # A writer that the block closed has written the whole file.
    io = StringIO.new
    size = Xlsxrb.write(io) do |w|
      rows.call(w)
      w.close
    end
    assert_equal(io.string.bytesize, size)

    assert_equal([String, String], [Xlsxrb.write(wb).class, Xlsxrb.write(&rows).class])
    assert_equal(Xlsxrb.write(wb).bytesize, Xlsxrb.write(StringIO.new, wb))
    assert_equal(Xlsxrb.write(&rows).bytesize, Xlsxrb.write(StringIO.new, &rows))
  end

  test "Xlsxrb.write and protection builders reject empty or non-String passwords" do
    wb = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }

    # nil password writes unencrypted ZIP
    assert_equal("PK".b, Xlsxrb.write(wb, password: nil).byteslice(0, 2))
    assert_equal("PK".b, Xlsxrb.write(password: nil) { |w| w.sheet("S") { |s| s.row([1]) } }.byteslice(0, 2))

    # Empty password raises ArgumentError on all Xlsxrb.write forms
    [
      -> { Xlsxrb.write(wb, password: "") },
      -> { Xlsxrb.write(StringIO.new, wb, password: "") },
      -> { Xlsxrb.write(password: "") { |w| w.sheet("S") { |s| s.row([1]) } } },
      -> { Xlsxrb.write(StringIO.new, password: "") { |w| w.sheet("S") { |s| s.row([1]) } } }
    ].each do |fn|
      err = assert_raise(ArgumentError, &fn)
      assert_equal("password must be a non-empty String", err.message)
    end

    unless defined?(RBS::Test)
      err = assert_raise(ArgumentError) { Xlsxrb.write(wb, password: 123) }
      assert_equal("password must be a non-empty String", err.message)
    end

    # Protection builders reject empty password in both build and stream modes
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_protection(password: "") } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.protected_range("r", "A1:B2", password: "") } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.workbook_protection(password: "") } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.sheet_protection(password: "") } } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.protected_range("r", "A1:B2", password: "") } } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.workbook_protection(password: "") } }
  end

  test "Image, Chart, and Shape unify drawing anchor attributes and round-trip offsets" do
    png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==".unpack1("m0")

    [
      [
        "build",
        lambda {
          Xlsxrb.write(Xlsxrb.build do |w|
            w.sheet("S") do |s|
              s.row([10, 20])
              s.image(png, extension: "png", from_column: 1, from_row: 2, to_column: 4, to_row: 8,
                           from_column_offset: 100, from_row_offset: 200, to_column_offset: 300, to_row_offset: 400)
              s.chart(:column, series: [{ values: "S!$A$1:$B$1" }], from_column: 2, from_row: 3, to_column: 6, to_row: 12,
                               from_column_offset: 111, from_row_offset: 222, to_column_offset: 333, to_row_offset: 444)
              s.shape(preset: :rect, text: "hi", from_column: 3, from_row: 4, to_column: 7, to_row: 9,
                      from_column_offset: 11, from_row_offset: 22, to_column_offset: 33, to_row_offset: 44)
            end
          end)
        }
      ],
      [
        "stream",
        lambda {
          Xlsxrb.write do |w|
            w.sheet("S") do |s|
              s.row([10, 20])
              s.image(png, extension: "png", from_column: 1, from_row: 2, to_column: 4, to_row: 8,
                           from_column_offset: 100, from_row_offset: 200, to_column_offset: 300, to_row_offset: 400)
              s.chart(:column, series: [{ values: "S!$A$1:$B$1" }], from_column: 2, from_row: 3, to_column: 6, to_row: 12,
                               from_column_offset: 111, from_row_offset: 222, to_column_offset: 333, to_row_offset: 444)
              s.shape(preset: :rect, text: "hi", from_column: 3, from_row: 4, to_column: 7, to_row: 9,
                      from_column_offset: 11, from_row_offset: 22, to_column_offset: 33, to_row_offset: 44)
            end
          end
        }
      ]
    ].each do |mode, producer|
      bytes = producer.call
      loaded = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
      rewritten = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes))))).sheet(0)
      streamed = Xlsxrb.read(StringIO.new(bytes)) { |ss| break ss.shapes }

      [loaded, rewritten].each do |ws|
        img = ws.images.first
        assert_equal([1, 2, 4, 8, 100, 200, 300, 400],
                     [img.from_column, img.from_row, img.to_column, img.to_row,
                      img.from_column_offset, img.from_row_offset, img.to_column_offset, img.to_row_offset], mode)

        chart = ws.charts.first
        assert_equal([2, 3, 6, 12, 111, 222, 333, 444],
                     [chart.from_column, chart.from_row, chart.to_column, chart.to_row,
                      chart.from_column_offset, chart.from_row_offset, chart.to_column_offset, chart.to_row_offset], mode)
        %i[from_col to_col from_col_off from_row_off to_col_off to_row_off].each do |old_key|
          refute(options_of(chart)&.key?(old_key), "options_of(chart) should not contain #{old_key}")
        end

        shape = ws.shapes.first
        assert_equal([3, 4, 7, 9, 11, 22, 33, 44],
                     [shape.from_column, shape.from_row, shape.to_column, shape.to_row,
                      shape.from_column_offset, shape.from_row_offset, shape.to_column_offset, shape.to_row_offset], mode)
        %i[from_col to_col from_col_off from_row_off to_col_off to_row_off from_colOff from_rowOff to_colOff to_rowOff].each do |old_key|
          refute(options_of(shape)&.key?(old_key), "options_of(shape) should not contain #{old_key}")
        end
      end

      assert_equal([3, 4, 7, 9, 11, 22, 33, 44],
                   [streamed.first.from_column, streamed.first.from_row, streamed.first.to_column, streamed.first.to_row,
                    streamed.first.from_column_offset, streamed.first.from_row_offset, streamed.first.to_column_offset, streamed.first.to_row_offset], mode)
    end

    # Builders reject abbreviated anchor keywords
    %i[from_col to_col from_col_off from_row_off to_col_off to_row_off].each do |old_key|
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.image(png, old_key => 1) } } }
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:bar, old_key => 1) } } }
      assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.shape(preset: :rect, old_key => 1) } } }
    end
  end

  test "load and write a file whose app.xml has HeadingPairs, as Excel writes it" do
    source = StringIO.new
    Xlsxrb.write(source) { |w| w.sheet("Data") { |s| s.row(["x", 1]) } }
    app_xml = <<~XML.delete("\n")
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
      <Application>Microsoft Excel</Application>
      <HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>
      <TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Data</vt:lpstr></vt:vector></TitlesOfParts>
      </Properties>
    XML
    reader = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(source.string))
    patched = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(patched) do |z|
      reader.entry_names.each { |name| z.add_binary_entry(name, name == "docProps/app.xml" ? app_xml : reader.read_entry(name).b) }
      z.add_binary_entry("docProps/app.xml", app_xml) unless reader.entry_names.include?("docProps/app.xml")
    end

    loaded = Xlsxrb.load(StringIO.new(patched.string))
    assert_equal([["Worksheets", 1]], loaded.app_properties.heading_pairs)

    rewritten = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
    assert_equal([["x", 1]], rewritten.sheets.first.rows.map { |r| r.cells.map(&:value) })
  end

  test "write a worksheet with one selection per pane" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.freeze_pane(row: 1, column: 2)
        s.row(%w[a b c])
      end
    end
    sheet = built.sheets.first.with(selection: [
                                      { pane: "topRight", active_cell: "C1", sqref: "C1" },
                                      { pane: "bottomLeft", active_cell: "A2", sqref: "A2" },
                                      { pane: "bottomRight", active_cell: "C2", sqref: "C2" }
                                    ])
    data = Xlsxrb.write(built.with(sheets: [sheet]))

    xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_entry("xl/worksheets/sheet1.xml")
    assert_equal(%w[topRight bottomLeft bottomRight], xml.scan(/<selection pane="(\w+)"/).flatten)
    assert_equal(%w[C1 A2 C2], Xlsxrb.load(StringIO.new(data)).sheets.first.selections.map(&:active_cell))
  end

  test "read and load report a missing path as Errno::ENOENT" do
    assert_raise_message("No such file or directory - missing.xlsx") { Xlsxrb.load("missing.xlsx") }
    assert_raise(Errno::ENOENT) { Xlsxrb.read("missing.xlsx") { |_sheet| nil } }
    assert_raise(Errno::EISDIR) { Xlsxrb.load(Dir.tmpdir) }
    assert_raise_message(/\ANo such file or directory - "x{60}"\.\.\. \(500 bytes\)\z/) { Xlsxrb.load("x" * 500) }
    # Bytes that are not an XLSX archive are still a format error, not a missing file.
    assert_raise(Xlsxrb::ZipError) { Xlsxrb.load(StringIO.new("\x00\x01not a zip".b)) }
  end

  test "read and load raise ArgumentError for unsupported source types" do
    omit "Passes unsupported argument types rejected by RBS::Test runtime hooks before ArgumentError" if defined?(RBS::Test)

    [nil, 123, :sym, {}].each do |bad_source|
      assert_raise(ArgumentError) { Xlsxrb.load(bad_source) }
      assert_raise(ArgumentError) { Xlsxrb.read(bad_source) { |_sheet| nil } }
      assert_raise(ArgumentError) { Xlsxrb.read(bad_source) }
    end
  end

  test "negative indices count from the end in a built and in a loaded workbook, as in an Array" do
    built = Xlsxrb.build do |b|
      b.sheet("First") { |s| s.row([1]) }
      b.sheet("Last") do |s|
        s.row(%w[a b c])
        s.row([])
        s.row({ "B" => "x", "E" => "y" })
      end
    end
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))].each do |wb|
      assert_equal("Last", wb[-1].name)
      assert_equal("First", wb.sheet(-2).name)
      assert_nil(wb[-3])

      sheet = wb[-1]
      assert_equal("y", sheet[-1, -1].value)
      assert_equal("x", sheet[-1, 1].value)
      assert_equal("c", sheet[-3, -1].value)
      assert_equal("a", sheet[0, -3].value)
      assert_nil(sheet[0, -4])
      assert_nil(sheet[-4, 0])

      last = sheet.rows.last
      assert_equal("y", last[-1].value)
      assert_nil(last[-2])
      assert_equal("x", last[-4].value)
      assert_nil(last[-6])
    end
  end

  test "sheet_view uses show_row_column_headers and rejects show_row_col_headers" do
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sheet_view(show_row_column_headers: false)
        s.row([1])
      end
    end
    assert_false(built.sheet(0).sheet_view.show_row_column_headers?)
    loaded_built = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    assert_false(loaded_built.sheet(0).sheet_view.show_row_column_headers?)

    streamed = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.sheet_view(show_row_column_headers: false)
        s.row([1])
      end
    end
    assert_false(Xlsxrb.load(StringIO.new(streamed)).sheet(0).sheet_view.show_row_column_headers?)

    err_b = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_view(show_row_col_headers: false) } } }
    assert_include(err_b.message, ":show_row_column_headers")
    err_s = assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.sheet_view(show_row_col_headers: false) } } }
    assert_include(err_s.message, ":show_row_column_headers")
  end

  test "errors are objects that name the sheet, row, and column of what they report" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Data") { |s| s.row([1, 2]) }
      w.sheet("More") { |s| s.row(["x"]) }
    end
    assert_equal([true, []], [workbook.valid?, workbook.errors])

    more = workbook.sheets[1]
    tall = workbook.with(sheets: [workbook.sheets[0], more.with(rows: [more.rows[0].with(height: 500.5)])])
    assert_false(tall.valid?)
    assert_equal(1, tall.errors.size)
    error = tall.errors.first
    assert_instance_of(Xlsxrb::Elements::ValidationError, error)
    assert_equal(["height 500.5 must be between 0 and 409.5 points", 1, "More", 0, nil], [error.message, error.sheet_index, error.sheet_name, error.row_index, error.column_index])
    text = 'Sheet "More" (index 1): row 0: height 500.5 must be between 0 and 409.5 points'
    assert_equal([text, "<#{text}>", text], [error.to_s, "<#{error}>", tall.errors.join("\n")])
    assert_equal({ 1 => [error] }, tall.errors.group_by(&:sheet_index))
    assert_equal(500.5, tall.sheets[error.sheet_index].rows.find { |row| row.index == error.row_index }.height)

    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(tall)))
    assert_equal(tall.errors, loaded.errors)
    assert_equal([[], []], [loaded.sheets[1].errors, loaded.sheets[1].rows[0].errors])
    Xlsxrb.read(StringIO.new(Xlsxrb.write(tall))) do |sheet|
      assert_equal([], sheet.errors)
      sheet.each_row { |row| assert_equal([], row.errors) }
    end
  end

  test "formula helpers raise for an expression that is not a String or is empty" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    [nil, 1, :a].each do |expression|
      assert_raise(ArgumentError.new("formula expression must be a String (got #{expression.inspect})")) { Xlsxrb.formula(expression) }
      assert_raise(ArgumentError.new("array_formula expression must be a String (got #{expression.inspect})")) { Xlsxrb.array_formula(expression, ref: "A1:A2") }
    end
    assert_raise(ArgumentError.new("shared_formula expression must be a String (got 1)")) { Xlsxrb.shared_formula(1, shared_index: 0) }
    ["", "=", " ", "= "].each do |expression|
      assert_raise(ArgumentError.new("formula expression must not be empty (got #{expression.inspect})")) { Xlsxrb.formula(expression) }
      assert_raise(ArgumentError.new("formula expression must not be empty (got #{expression.inspect})")) { Xlsxrb.formula(expression, type: :array) }
      assert_raise(ArgumentError.new("array_formula expression must not be empty (got #{expression.inspect})")) { Xlsxrb.array_formula(expression) }
    end

    assert_equal(["A1+1", "A1+1", "="], [Xlsxrb.formula("A1+1").expression, Xlsxrb.formula("=A1+1").expression, Xlsxrb.formula("==").expression])
    assert_equal(["", :shared], [Xlsxrb.formula("", shared_index: 0).expression, Xlsxrb.formula("", type: :shared).type])
    assert_equal(["", "", "A1*2"], [Xlsxrb.shared_formula(shared_index: 0).expression, Xlsxrb.shared_formula("", shared_index: 0).expression, Xlsxrb.shared_formula("A1*2", shared_index: 0, ref: "B1:B2").expression])
    assert_equal("SUM(A1:A2)", Xlsxrb.array_formula("SUM(A1:A2)", ref: "B1:B2").expression)
  end

  test "raw_value is the stored text of a value in built, loaded, and streamed cells" do
    values = ["text", 1, 1.5, true, false, BigDecimal("2.5"), Xlsxrb.rich_text("rich"), nil, "text", Xlsxrb::Elements::CellError.new(code: "#N/A")]
    expected = ["text", "1", "1.5", "1", "0", "2.5", "rich", nil, "text", "#N/A"]
    fill = ->(w) { w.sheet("S") { |s| s.row(values) } }
    built = Xlsxrb.build(&fill)
    assert_equal(expected, built.sheets.first.rows.first.raw_values)

    files = [Xlsxrb.write(built), Xlsxrb.write(&fill), Xlsxrb.write(shared_strings: false, &fill)]
    files.each_with_index do |bytes, index|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(expected, loaded.sheets.first.rows.first.raw_values, "file #{index}")
      assert_equal(expected.compact, loaded.sheets.first.rows.first.cells.map(&:raw_value), "file #{index}")
      streamed = []
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row { |row| streamed << row.raw_values } }
      assert_equal([expected], streamed, "file #{index}")
    end
  end

  test "a workbook that is closed or built raises for new sheets and styles, and closing twice does nothing" do
    writer = nil
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      writer = w
      w.sheet("S") { |s| s.row([1]) }
    end
    written = io.string.dup
    closed = Xlsxrb::Error.new("The workbook is closed: configure it and define its sheets and styles inside the block given to Xlsxrb.write")
    assert_raise(closed) { writer.sheet("T") }
    assert_raise(closed) { writer.style("bold", bold: true) }
    assert_raise(closed) { writer.cell_style("Heading 1", builtin_id: 16) }
    assert_nil(writer.close)
    assert_nil(writer.close)
    assert_equal(written, io.string)
    assert_equal(["S"], Xlsxrb.load(StringIO.new(written)).sheet_names)

    empty = Xlsxrb::StreamWriter.new(StringIO.new)
    assert_raise(ArgumentError.new("Workbook must contain at least one sheet (Excel limitation)")) { empty.close }
    assert_nil(empty.close)
    assert_raise(closed) { empty.sheet("S") }

    builder = nil
    workbook = Xlsxrb.build do |w|
      builder = w
      w.sheet("S") { |s| s.row([1]) }
    end
    built = Xlsxrb::Error.new("The workbook is built: configure it and define its sheets and styles inside the block given to Xlsxrb.build")
    assert_raise(built) { builder.sheet("T") }
    assert_raise(built) { builder.style("bold", bold: true) }
    assert_raise(built) { builder.cell_style("Heading 1", builtin_id: 16) }
    assert_equal(["S"], workbook.sheet_names)
  end

  test "every method that configures or writes raises Xlsxrb::Error once the workbook is built or closed" do
    workbook_calls = {
      "active_sheet=" => ->(w) { w.active_sheet = 0 },
      "app_properties" => ->(w) { w.app_properties(company: "C") },
      "app_properties=" => ->(w) { w.app_properties = { company: "C" } },
      "calculation_properties" => ->(w) { w.calculation_properties(full_calculation_on_load: true) },
      "calculation_properties=" => ->(w) { w.calculation_properties = { full_calculation_on_load: true } },
      # The names that 0.4.0 removes.
      "calc_properties" => ->(w) { without_warnings { w.calc_properties(full_calculation_on_load: true) } },
      "calc_properties=" => ->(w) { without_warnings { w.calc_properties = { full_calculation_on_load: true } } },
      "cell_style" => ->(w) { w.cell_style("Heading 1", builtin_id: 16) },
      "code_name=" => ->(w) { w.code_name = "Book" },
      "core_properties" => ->(w) { w.core_properties(title: "T") },
      "core_properties=" => ->(w) { w.core_properties = { title: "T" } },
      "custom_property" => ->(w) { w.custom_property("key", "value") },
      "default_font" => ->(w) { w.default_font("Arial", 10) },
      "defined_name" => ->(w) { w.defined_name("Name", "S!$A$1") },
      "first_sheet=" => ->(w) { w.first_sheet = 0 },
      "sheet" => ->(w) { w.sheet("T") },
      "show_sheet_tabs=" => ->(w) { w.show_sheet_tabs = false },
      "style" => ->(w) { w.style(:bold, bold: true) },
      "tab_ratio=" => ->(w) { w.tab_ratio = 500 },
      "workbook_properties" => ->(w) { w.workbook_properties(code_name: "Book") },
      "workbook_properties=" => ->(w) { w.workbook_properties = { code_name: "Book" } },
      "workbook_protection" => ->(w) { w.workbook_protection(lock_structure: true) },
      "workbook_protection=" => ->(w) { w.workbook_protection = { lock_structure: true } },
      "workbook_view" => ->(w) { w.workbook_view(tab_ratio: 500) },
      "workbook_view=" => ->(w) { w.workbook_view = { tab_ratio: 500 } }
    }.transform_keys(&:to_sym)
    workbook_getters = %i[app_properties calculation_properties core_properties workbook_properties workbook_protection workbook_view]
    workbook_readers = %i[[] active_sheet code_name custom_properties defined_names first_sheet sheet_names show_sheet_tabs? styles tab_ratio]

    sheet_calls = {
      "<<" => ->(s) { s << [1] },
      "auto_filter=" => ->(s) { s.auto_filter = "A1:B2" },
      "background_image=" => ->(s) { s.background_image = nil },
      "cell_watch" => ->(s) { s.cell_watch("A1") },
      "chart" => ->(s) { s.chart(:bar) { |c| c.series(values: "S!$A$1:$A$1") } },
      "code_name=" => ->(s) { s.code_name = "Sheet" },
      "column" => ->(s) { s.column(0, width: 12) },
      "column_break" => ->(s) { s.column_break(1) },
      "comment" => ->(s) { s.comment("A1", "Note") },
      "conditional_format" => ->(s) { s.conditional_format("A1:A2", type: :cell_is, operator: :greater_than, formula: "0", fill_color: "FFEEAA") },
      "data_validation" => ->(s) { s.data_validation("A1:A2", type: :list, list: %w[X Y]) },
      "defined_name" => ->(s) { s.defined_name("Local", "S!$A$1") },
      "filter_column" => ->(s) { s.filter_column(0, ["A"]) },
      "fit_to_page=" => ->(s) { s.fit_to_page = true },
      "freeze_pane" => ->(s) { s.freeze_pane(row: 1) },
      "freeze_pane=" => ->(s) { s.freeze_pane = nil },
      "group_columns" => ->(s) { s.group_columns(0..1, outline_level: 1) },
      "group_rows" => ->(s) { s.group_rows(outline_level: 1) { nil } },
      "header_footer" => ->(s) { s.header_footer(odd_header: "&CTitle") },
      "header_footer=" => ->(s) { s.header_footer = { odd_header: "&CTitle" } },
      "header_footer_image" => ->(s) { s.header_footer_image("png", position: :left_header, extension: "png") },
      "hyperlink" => ->(s) { s.hyperlink("A1", "https://example.com") },
      "ignored_error" => ->(s) { s.ignored_error("A1", evaluation_error: true) },
      "image" => ->(s) { s.image("png") },
      "merge" => ->(s) { s.merge("A1:B1") },
      "outline_properties" => ->(s) { s.outline_properties(summary_below: false) },
      "outline_properties=" => ->(s) { s.outline_properties = { summary_below: false } },
      "page_margins" => ->(s) { s.page_margins(left: 1.0) },
      "page_margins=" => ->(s) { s.page_margins = { left: 1.0 } },
      "page_setup" => ->(s) { s.page_setup(orientation: :landscape) },
      "page_setup=" => ->(s) { s.page_setup = { orientation: :landscape } },
      "phonetic_properties=" => ->(s) { s.phonetic_properties = { font_id: 0 } },
      "pivot_table" => ->(s) { s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [{ field: 1 }]) },
      "print_area=" => ->(s) { s.print_area = "A1:B2" },
      "print_options" => ->(s) { s.print_options(grid_lines: true) },
      "print_options=" => ->(s) { s.print_options = { grid_lines: true } },
      "print_titles" => ->(s) { s.print_titles(rows: "1:1") },
      "print_titles=" => ->(s) { s.print_titles = { rows: "1:1" } },
      "protected_range" => ->(s) { s.protected_range("Range", "A1:B2") },
      "row" => ->(s) { s.row([1]) },
      "row_break" => ->(s) { s.row_break(1) },
      "selection" => ->(s) { s.selection("A1") },
      "selection=" => ->(s) { s.selection = { active_cell: "A1" } },
      "shape" => ->(s) { s.shape(preset: :rect) },
      "sheet_calculation_properties" => ->(s) { s.sheet_calculation_properties(full_calculation_on_load: true) },
      "sheet_calculation_properties=" => ->(s) { s.sheet_calculation_properties = { full_calculation_on_load: true } },
      # The names that 0.4.0 removes.
      "sheet_calc_properties" => ->(s) { without_warnings { s.sheet_calc_properties(full_calculation_on_load: true) } },
      "sheet_calc_properties=" => ->(s) { without_warnings { s.sheet_calc_properties = { full_calculation_on_load: true } } },
      "sheet_format" => ->(s) { s.sheet_format(default_row_height: 20) },
      "sheet_format=" => ->(s) { s.sheet_format = { default_row_height: 20 } },
      "sheet_properties" => ->(s) { s.sheet_properties(filter_mode: false) },
      "sheet_properties=" => ->(s) { s.sheet_properties = { filter_mode: false } },
      "sheet_protection" => ->(s) { s.sheet_protection(sheet: true) },
      "sheet_protection=" => ->(s) { s.sheet_protection = { sheet: true } },
      "sheet_view" => ->(s) { s.sheet_view(show_grid_lines: false) },
      "sheet_view=" => ->(s) { s.sheet_view = { show_grid_lines: false } },
      "skip_rows" => ->(s) { s.skip_rows(1) },
      "sort_state" => ->(s) { s.sort_state("A1:B2", [{ ref: "A2:A2" }]) },
      "sort_state=" => ->(s) { s.sort_state = nil },
      "sparkline_group" => ->(s) { s.sparkline_group(sparklines: [{ formula: "A1:B1", sqref: "C1" }]) },
      "split_pane" => ->(s) { s.split_pane(x_split: 100) },
      "split_pane=" => ->(s) { s.split_pane = nil },
      "state=" => ->(s) { s.state = :hidden },
      "style" => ->(s) { s.style(:italic, italic: true) },
      "tab_color=" => ->(s) { s.tab_color = "FF0000" },
      "table" => ->(s) { s.table("A1:B2", columns: %w[A B]) },
      "threaded_comment" => ->(s) { s.threaded_comment("A1", "Thread") }
    }.transform_keys(&:to_sym)
    sheet_getters = %i[
      freeze_pane header_footer outline_properties page_margins page_setup print_options print_titles selection
      sheet_calculation_properties sheet_format sheet_properties sheet_protection sheet_view sort_state split_pane
    ]
    sheet_readers = %i[auto_filter background_image code_name columns fit_to_page? ignored_errors name phonetic_properties print_area state tab_color]
    # What a stream keeps for a sheet is read while the sheet is the one being written.
    sheet_collections = %i[
      merged_cells hyperlinks hyperlinks_by_ref tables data_validations conditional_formats comments threaded_comments sparkline_groups
      pivot_tables row_breaks column_breaks protected_ranges cell_watches filter_columns selections
    ]

    # Every public method is either in a table above or named here, so a new method has to be classified.
    internal = { Xlsxrb::WorksheetBuilder => %i[close defined_names name_pivot_fields row_values snapshot styles],
                 Xlsxrb::StreamWriter => %i[cleanup! close compression_level current_sheet internal_sheet_setup shared_strings? start_sheet_entry] }
    { Xlsxrb::WorkbookBuilder => workbook_calls.keys + workbook_readers,
      Xlsxrb::StreamWriter => workbook_calls.keys + workbook_readers,
      Xlsxrb::WorksheetBuilder => sheet_calls.keys + sheet_readers + sheet_collections,
      Xlsxrb::StreamWriter::WorksheetProxy => sheet_calls.keys + sheet_readers + sheet_collections }.each do |klass, names|
      # RBS runtime checks add a public alias for each method they wrap.
      public_methods = klass.public_instance_methods(false).reject { |name| name.to_s.include?("__RBS_TEST_") }
      assert_equal((names + internal.fetch(klass, [])).sort, public_methods.sort, klass.name)
    end

    builder = nil
    built_sheet = nil
    workbook = Xlsxrb.build do |w|
      builder = w
      built_sheet = w.sheet("S")
      built_sheet.row([1])
    end
    workbook_calls.each do |name, call|
      error = assert_raise(Xlsxrb::Error, "WorkbookBuilder##{name}") { call.call(builder) }
      assert_equal("The workbook is built: configure it and define its sheets and styles inside the block given to Xlsxrb.build", error.message, name.to_s)
    end
    sheet_calls.each do |name, call|
      error = assert_raise(Xlsxrb::Error, "WorksheetBuilder##{name}") { call.call(built_sheet) }
      assert_equal("The workbook is built: configure sheet 'S' and add its rows inside the block given to Xlsxrb.build", error.message, name.to_s)
    end
    assert_same(built_sheet, builder["S"])
    (workbook_getters + workbook_readers - %i[[]]).each { |name| assert_nothing_raised("WorkbookBuilder##{name}") { builder.public_send(name) } }
    (sheet_getters + sheet_readers + sheet_collections).each { |name| assert_nothing_raised("WorksheetBuilder##{name}") { built_sheet.public_send(name) } }
    assert_nil(builder.core_properties.title)
    assert_empty(builder.custom_properties)
    assert_nil(built_sheet.freeze_pane)
    assert_equal(["S"], workbook.sheet_names)
    assert_equal([[1]], workbook.sheets[0].rows.map(&:values))

    writer = nil
    written_sheet = nil
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      writer = w
      written_sheet = w.sheet("S")
      written_sheet.row([1])
    end
    written = io.string.dup
    workbook_calls.each do |name, call|
      error = assert_raise(Xlsxrb::Error, "StreamWriter##{name}") { call.call(writer) }
      assert_equal("The workbook is closed: configure it and define its sheets and styles inside the block given to Xlsxrb.write", error.message, name.to_s)
    end
    sheet_calls.each do |name, call|
      error = assert_raise(Xlsxrb::Error, "WorksheetProxy##{name}") { call.call(written_sheet) }
      assert_equal("The workbook is closed: configure sheet 'S' and write its rows inside the block given to Xlsxrb.write", error.message, name.to_s)
    end
    (workbook_getters + workbook_readers - %i[[]]).each { |name| assert_nothing_raised("StreamWriter##{name}") { writer.public_send(name) } }
    sheet_collections.each do |name|
      error = assert_raise(Xlsxrb::Error, "WorksheetProxy##{name}") { written_sheet.public_send(name) }
      assert_equal("The workbook is closed: configure sheet 'S' and write its rows inside the block given to Xlsxrb.write", error.message, name.to_s)
    end
    assert_equal("S", writer["S"].name)
    assert_nil(writer.core_properties.title)
    assert_empty(writer.custom_properties)
    assert_equal(written, io.string)
    assert_equal([[1]], Xlsxrb.load(StringIO.new(written)).sheets[0].rows.map(&:values))
  end

  test "a sheet being built or streamed reads what it holds so far as the built worksheet holds it" do
    read = {}
    definition = lambda do |w|
      w.style(:bold, bold: true)
      w.sheet("S") do |s|
        key = w.class
        empty = { hyperlinks: {}, hyperlinks_by_ref: {}, filter_columns: {} }
        read[[key, :empty]] = SHEET_COLLECTION_READERS.to_h { |name| [name, s.public_send(name)] }
        assert_equal(SHEET_COLLECTION_READERS.to_h { |name| [name, empty.fetch(name, [])] }, read[[key, :empty]])

        s.selection("A2")
        s.row(%w[a b c d])
        s.row([1, 2, 3, 4])
        s.row([5, 6, 7, 8])
        s.merge("F1:G2")
        merged = s.merged_cells
        s.merge("F4:G4")
        # What was read is a copy: it is frozen and does not follow the sheet.
        assert_equal([["F1:G2"], %w[F1:G2 F4:G4]], [merged, s.merged_cells])
        s.hyperlink("a1", "https://example.com")
        s.hyperlink("A1", "https://example.org", tooltip: "second")
        s.hyperlink("B1:C1", location: "S!A1")
        s.table("A1:D3", name: "T", columns: %w[a b c d], style_info: { name: "TableStyleMedium2", show_row_stripes: true })
        s.data_validation("E1:E5", type: :whole, operator: :between, formula1: "1", formula2: "10", prompt: "p")
        s.conditional_format("A2:A3", type: :expression, formulas: "A2>1", bold: true)
        s.conditional_format("B2:B3", type: :data_bar)
        s.comment("B1", "note", author: "me")
        s.threaded_comment("C1", "thread", author: "me", id: "{00000000-0000-0000-0000-000000000001}", created: "2026-01-01T00:00:00Z")
        s.sparkline_group(sparklines: [{ formula: "S!A2:D2", sqref: "H2" }], type: :column)
        s.row_break(1)
        s.column_break(2)
        s.protected_range("R", "A1:B2")
        s.cell_watch("A1")
        s.auto_filter = "A1:D3"
        s.filter_column(0, { type: :filters, values: ["1"] })
        s.pivot_table("A1:D3", destination: "J1", name: "P", row_fields: [0], data_fields: [{ field: 1, name: "Sum" }])
        read[key] = SHEET_COLLECTION_READERS.to_h { |name| [name, s.public_send(name)] }
      end
      w.sheet("Next") do |s|
        s.merge("A1:B1")
        assert_equal(["A1:B1"], s.merged_cells)
        assert_equal({}, s.hyperlinks)
      end
    end
    built = Xlsxrb.build(&definition)
    Xlsxrb.write(StringIO.new, &definition)

    sheet = built.sheet("S")
    from_builder = read.fetch(Xlsxrb::WorkbookBuilder)
    assert_equal(from_builder, read.fetch(Xlsxrb::StreamWriter))
    from_builder.each do |name, held|
      assert_true(Ractor.shareable?(held), name.to_s)
      assert_false(held.empty?, name.to_s)
    end
    # The workbook gives a table its id, display name, and filter, and a rule its priority and its format, when it is built.
    assigned = {
      tables: sheet.tables.map { |table| table.with(id: nil, display_name: nil, auto_filter: nil) },
      conditional_formats: [
        Xlsxrb::Elements::ConditionalFormat.new(sqref: "A2:A3", type: :expression, formulas: ["A2>1"], bold: true),
        Xlsxrb::Elements::ConditionalFormat.new(sqref: "B2:B3", type: :data_bar)
      ]
    }
    SHEET_COLLECTION_READERS.each { |name| assert_equal(assigned.fetch(name) { sheet.public_send(name) }, from_builder.fetch(name), name.to_s) }
    assert_equal(%w[A1 B1:C1], from_builder[:hyperlinks].keys)
    assert_equal("https://example.org", from_builder[:hyperlinks]["A1"].url)
    # The hyperlinks by reference are what hyperlinks returns in the 0.3 series, and each knows its reference.
    assert_equal([from_builder[:hyperlinks], %w[A1 B1:C1]], [from_builder[:hyperlinks_by_ref], from_builder[:hyperlinks_by_ref].values.map(&:ref)])
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheet("S")
    streamed = nil
    Xlsxrb.read(StringIO.new(Xlsxrb.write(built))) { |stream_sheet| streamed ||= [stream_sheet.hyperlinks, stream_sheet.hyperlinks_by_ref] }
    [[sheet.hyperlinks, sheet.hyperlinks_by_ref], [loaded.hyperlinks, loaded.hyperlinks_by_ref], streamed].each do |links, by_ref|
      assert_same(links, by_ref)
      assert_equal([%w[A1 B1:C1], %w[A1 B1:C1], true], [by_ref.keys, by_ref.values.map(&:ref), Ractor.shareable?(by_ref)])
    end
    # The hyperlink of a cell is the one the worksheet holds for it.
    assert_equal(%w[A1 A1], [sheet, loaded].map { |worksheet| worksheet.rows[0].cells[0].hyperlink.ref })
  end

  SHEET_COLLECTION_READERS = %i[
    merged_cells hyperlinks hyperlinks_by_ref tables data_validations conditional_formats comments threaded_comments sparkline_groups
    pivot_tables row_breaks column_breaks protected_ranges cell_watches filter_columns selections
  ].freeze

  test "a stream sheet reads what it holds only while it is the sheet being written" do
    first = nil
    Xlsxrb.write(StringIO.new) do |w|
      first = w.sheet("First")
      first.merge("A1:B1")
      assert_equal(["A1:B1"], first.merged_cells)
      w.sheet("Second") do |second|
        SHEET_COLLECTION_READERS.each do |name|
          error = assert_raise(Xlsxrb::Error, name.to_s) { first.public_send(name) }
          assert_equal("Sheet 'First' is no longer active. In streaming mode, you cannot write to a previous sheet.", error.message)
        end
        assert_equal([], second.merged_cells)
      end
    end
  end

  test "the ZIP writer raises Xlsxrb::Error when it is closed or has no entry open" do
    zip = Xlsxrb::Ooxml::ZipWriter.new(StringIO.new)
    no_entry = Xlsxrb::Error.new("No entry started")
    assert_raise(no_entry) { zip.write_data("x") }
    assert_raise(no_entry) { zip.finish_entry }
    zip.add_entry("a.txt", "a")
    zip.close
    closed = Xlsxrb::Error.new("ZipWriter is closed")
    assert_raise(closed) { zip.add_entry("b.txt", "b") }
    assert_raise(closed) { zip.add_binary_entry("b.bin", "b") }
    assert_raise(closed) { zip.start_entry("b.txt") }
    assert_raise(closed) { zip.copy_raw_entry("b.txt", StringIO.new, data_offset: 0, compressed_size: 0, uncompressed_size: 0, crc32: 0) }

    root = File.expand_path("..", __dir__)
    untyped = Dir[File.join(root, "lib/**/*.rb")].flat_map do |path|
      File.foreach(path, encoding: Encoding::UTF_8).with_index(1).filter_map do |line, number|
        "#{path.delete_prefix("#{root}/")}:#{number}" if line.match?(/\braise\s+["'%]/)
      end
    end
    assert_equal([], untyped, "raise with only a message raises RuntimeError; name Xlsxrb::Error or one of its subclasses")
  end

  test "cell values that a cell cannot hold are rejected when built and when streamed" do
    modes = { build: ->(&block) { Xlsxrb.build(&block) }, write: ->(&block) { Xlsxrb.write(StringIO.new, &block) } }
    cell = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }.sheets.first.rows.first.cells.first
    [1r / 3, Complex(1, 2), :a, cell].each do |value|
      shown = value.inspect.then { |text| text.length > 100 ? "#{text[0, 100]}..." : text }
      message = "Invalid cell value type or value: #{value.class} for value #{shown}; give its text, such as value.to_s, or a number (cell A1)"
      message = "An Elements::Cell is no value of a cell; give its value, as cell.value or row.values (cell A1)" if value.is_a?(Xlsxrb::Elements::Cell)
      modes.each do |mode, run|
        assert_raise(ArgumentError.new(message), "#{mode} #{value.class}") { run.call { |w| w.sheet("S") { |s| s.row([value]) } } }
        assert_raise(ArgumentError.new(message), "#{mode} styled #{value.class}") do
          run.call do |w|
            w.style("b", bold: true)
            w.sheet("S") { |s| s.row([value], cell_styles: "b") }
          end
        end
      end
    end
    [Float::NAN, Float::INFINITY, BigDecimal("NaN"), BigDecimal("-Infinity")].each do |value|
      modes.each do |mode, run|
        assert_raise(ArgumentError, "#{mode} #{value.inspect}") { run.call { |w| w.sheet("S") { |s| s.row([value]) } } }
        assert_raise(ArgumentError, "#{mode} styled #{value.inspect}") do
          run.call do |w|
            w.style("b", bold: true)
            w.sheet("S") { |s| s.row([value], cell_styles: "b") }
          end
        end
      end
    end

    values = [2**80, 1.5, BigDecimal("2.5")]
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style("b", bold: true)
      w.sheet("S") do |s|
        s.row(values)
        s.row(values, cell_styles: "b")
      end
    end
    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal([[2**80, 1.5, 2.5], [2**80, 1.5, 2.5]], loaded.sheets.first.rows.map { |row| row.cells.map(&:value) })
    built = Xlsxrb.build { |w| w.sheet("S") { |s| s.row(values) } }
    assert_equal([values, []], [built.sheets.first.rows.first.cells.map(&:value), built.errors])
    rational = built.with(sheets: [built.sheets.first.with(rows: [built.sheets.first.rows.first.with(cells: [cell.with(value: 1r / 3)])])])
    assert_equal(
      ["Sheet \"S\" (index 0): row 0, column 0: unsupported value type: Rational ((1/3)) \u2014 supported types: String, Integer, " \
       "finite Float or BigDecimal, true/false, Date, Time, Formula, RichText, CellError, or nil"],
      rational.errors.map(&:to_s)
    )
  end

  test "row and << raise ArgumentError for values that are not the cells of a row when built and when streamed" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    modes = { build: ->(&block) { Xlsxrb.build(&block) }, write: ->(&block) { Xlsxrb.write(StringIO.new, &block) } }
    modes.each do |mode, make|
      [nil, 5, true, 1.5, 1..3, Date.new(2026, 1, 1)].each do |values|
        message = "row expects an Array or a Hash of cell values, got #{values.inspect}"

        assert_raise(ArgumentError.new(message), "#{mode} row #{values.inspect}") { make.call { |w| w.sheet("S") { |s| s.row(values) } } }
        assert_raise(ArgumentError.new(message), "#{mode} << #{values.inspect}") { make.call { |w| w.sheet("S") { |s| s << values } } }
      end
    end
    assert_raise(ArgumentError.new('row expects an Array or a Hash of cell values, got "x"')) { Xlsxrb.build { |w| w.sheet("S") { |s| s.row("x") } } }
  end

  test "a stream writes a row read by its characters on a sheet that has a chart as it does on one that has none" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    rows = lambda do |chart|
      bytes = Xlsxrb.write do |w|
        w.sheet("S") do |s|
          s.row([1, 2])
          s.chart(:column, series: [{ categories: "S!$A$2:$B$2", values: "S!$A$4:$B$4" }]) if chart
          s.row("ab")
          s << :cd
          s.row(Struct.new(:a, :b).new(nil, 3))
          assert_raise(ArgumentError.new("row expects an Array or a Hash of cell values, got nil")) { s.row(nil) }
          s.row([4])
        end
      end
      files = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
      sheet = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
      [sheet.rows.map { |row| [row.index, row.cells.map(&:value)] }, files["xl/charts/chart1.xml"]]
    end
    plain, = rows.call(false)
    charted, chart_xml = rows.call(true)

    assert_equal([[0, [1, 2]], [1, %w[a b]], [2, %w[c d]], [3, [3]], [4, [4]]], plain)
    assert_equal(plain, charted)
    # The chart holds the values of the rows written after it, read as the rows are.
    assert_equal(%w[a b], chart_xml[%r{<c:strCache>.*?</c:strCache>}m].scan(%r{<c:v>([^<]*)</c:v>}).flatten)
    assert_equal([%w[1 3]], chart_xml[%r{<c:numCache>.*?</c:numCache>}m].scan(%r{<c:pt idx="(\d+)"><c:v>([^<]*)</c:v>}))
  end

  test "a row that is rejected for its values takes no row of the sheet" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row(["first"])
        assert_raise(ArgumentError) { s.row(nil) }
        s.row({ "B" => "second" })
        # A Struct has the readers of an Array and was written before the check as well.
        s.row(Struct.new(:a, :b).new("third", 3))
      end
    end
    io = StringIO.new
    Xlsxrb.write(io, &definition)

    [Xlsxrb.build(&definition), Xlsxrb.load(StringIO.new(io.string))].each do |workbook|
      rows = workbook.sheets.first.rows

      assert_equal([0, 1, 2], rows.map(&:index))
      assert_equal([["first"], ["second"], ["third", 3]], rows.map { |row| row.cells.map(&:value) })
    end
  end

  test "style options reject values of the wrong type or outside their range when built and when streamed" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    modes = { build: ->(&block) { Xlsxrb.build(&block) }, write: ->(&block) { Xlsxrb.write(StringIO.new, &block) } }
    {
      { bold: "false" } => 'Invalid bold: "false" (expected true or false)',
      { font: { italic: 1 } } => "Invalid italic: 1 (expected true or false)",
      { font_size: -1 } => "Invalid font_size: -1 (expected a number in 1.0..409.0)",
      { font: { size: "12" } } => 'Invalid font_size: "12" (expected a number in 1.0..409.0)',
      { font_name: :Arial } => "Invalid font_name: :Arial (expected a String)",
      { text_rotation: 999 } => "Invalid text_rotation: 999 (expected an Integer in -90..180 or an Integer in 255..255)",
      { alignment: { indent: "2" } } => 'Invalid indent: "2" (expected an Integer in 0..250)',
      { alignment: { reading_order: :rtl } } => "Invalid reading_order: :rtl (expected an Integer in 0..4294967295)",
      { alignment: { reading_order: -1 } } => "Invalid reading_order: -1 (expected an Integer in 0..4294967295)",
      { alignment: { relative_indent: 1.5 } } => "Invalid relative_indent: 1.5 (expected an Integer in -2147483648..2147483647)",
      { wrap_text: "yes" } => 'Invalid wrap_text: "yes" (expected true or false)',
      { protection: { locked: 0 } } => "Invalid locked: 0 (expected true or false)",
      { number_format: :date } => "Invalid number_format: :date (expected an Integer in 0..4294967295 or a String)"
    }.each do |opts, message|
      modes.each do |mode, run|
        assert_raise(ArgumentError.new(message), "#{mode} #{opts}") { run.call { |w| w.style("s", **opts) } }
        assert_raise(ArgumentError.new(message), "#{mode} inline #{opts}") { run.call { |w| w.sheet("S") { |s| s.row([1], cell_styles: [opts]) } } }
      end
    end

    define = lambda do |w|
      w.style("s", bold: true, font_size: 11.5, font_name: "Arial", text_rotation: 255, indent: 250, wrap_text: false, number_format: "0.00")
      w.sheet("S") { |s| s.row([1], cell_styles: "s") }
    end
    io = StringIO.new
    Xlsxrb.write(io, &define)
    [Xlsxrb.build(&define), Xlsxrb.load(StringIO.new(io.string))].each do |workbook|
      assert_equal([], workbook.errors)
      xf = workbook.styles.cell_format(workbook.sheets.first.rows.first.cells.first.style_index)
      font = workbook.styles.font(xf.font_id)
      assert_equal([true, 11.5, "Arial"], [font.bold?, font.size, font.name])
      assert_equal([255, 250, false], [xf.alignment.text_rotation, xf.alignment.indent, xf.alignment.wrap_text?])
      assert_equal("0.00", workbook.styles.number_format_code(xf.number_format_id))
    end
  end

  test "cell_style takes the outline level as outline_level and warns for i_level" do
    assert_renamed_keyword(:outline_level, :i_level, 1, context: "cell_style", part: "xl/styles.xml", xml: '<cellStyle name="H" xfId="1" iLevel="1"/>', scope: :workbook) { |w, level| w.cell_style("H", bold: true, **level) }
    built = Xlsxrb.build do |w|
      w.cell_style("H", outline_level: 0, i_level: nil)
      w.cell_style("I", outline_level: nil, i_level: nil)
      w.sheet("S") { |s| s.row([1]) }
    end
    assert_equal([nil, 0, nil], built.styles.cell_styles.map(&:outline_level))
  end

  test "document properties, headers, and ignored errors take whole words, and warn for doc and eval" do
    app = { context: "app_properties", part: "docProps/app.xml", scope: :workbook }
    assert_renamed_keyword(:document_security, :doc_security, 2, **app, xml: "<DocSecurity>2</DocSecurity>") { |w, security| w.app_properties(**security) }
    assert_renamed_keyword(:shared_document, :shared_doc, true, **app, xml: "<SharedDoc>true</SharedDoc>") { |w, shared| w.app_properties(**shared) }
    assert_renamed_keyword(:shared_document, :shared_doc, true, **app, xml: "<SharedDoc>true</SharedDoc>") { |w, shared| w.app_properties = shared }
    sheet = { part: "xl/worksheets/sheet1.xml" }
    assert_renamed_keyword(:scale_with_document, :scale_with_doc, false, **sheet, context: "header_footer", xml: 'scaleWithDoc="0"') { |s, scale| s.header_footer(odd_header: "a", **scale) }
    assert_renamed_keyword(:scale_with_document, :scale_with_doc, false, **sheet, context: "header_footer=", xml: 'scaleWithDoc="0"') { |s, scale| s.header_footer = { odd_header: "a", **scale } }
    assert_renamed_keyword(:evaluation_error, :eval_error, true, **sheet, context: "ignored_error", xml: '<ignoredError sqref="A1" evalError="1"/>') { |s, error| s.ignored_error("A1", **error) }
  end

  test "the properties and the header of a workbook that was read are given to another without a warning" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    bytes = Xlsxrb.write do |w|
      w.app_properties(document_security: 2, shared_document: true)
      w.sheet("S") { |s| s.row([1]) || s.header_footer(odd_header: "a", scale_with_document: false) }
    end
    read = Xlsxrb.load(StringIO.new(bytes))
    copy = lambda do |w|
      w.app_properties = read.app_properties
      w.sheet("S") { |s| s.row([1]) || s.header_footer = read[0].header_footer }
    end
    assert_equal("", capture_warnings do
      [Xlsxrb.write(Xlsxrb.build(&copy)), Xlsxrb.write(&copy)].each do |file|
        again = Xlsxrb.load(StringIO.new(file))
        assert_equal([read.app_properties.document_security, true, false],
                     [again.app_properties.document_security, again.app_properties.shared_document?, again[0].header_footer.scale_with_document?])
      end
    end)
  end

  test "conditional_format takes the limits of a scale, a bar, and icons as thresholds and warns for cfvo, val, and gte" do
    sheet = { part: "xl/worksheets/sheet1.xml" }
    ends = [{ type: :min }, { type: :max }]
    icons = [{ type: :percent, value: 0 }, { type: :percent, value: 10 }, { type: :percent, value: 20 }]
    assert_renamed_keyword(:thresholds, :cfvo, ends, **sheet, context: "color_scale", xml: '<cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/>') { |s, limits| s.conditional_format("A1:A9", color_scale: { colors: %w[FF0000 00FF00], **limits }) }
    assert_renamed_keyword(:thresholds, :cfvo, ends, **sheet, context: "data_bar", xml: '<dataBar><cfvo type="min"/><cfvo type="max"/>') { |s, limits| s.conditional_format("A1:A9") { |cf| cf.data_bar = { color: "FF0000", **limits } } }
    assert_renamed_keyword(:thresholds, :cfvo, icons, **sheet, context: "icon_set", xml: '<cfvo type="percent" val="20"/></iconSet>') { |s, limits| s.conditional_format("A1:A9", icon_set: { icon_style: :three_arrows, **limits }) }
    limit = { type: :number, value: 5 }
    assert_renamed_keyword(:value, :val, 5, **sheet, context: "data_bar thresholds", xml: '<cfvo type="num" val="5"/>') { |s, value| s.conditional_format("A1:A9", data_bar: { thresholds: [{ type: :number, **value }, { type: :max }] }) }
    assert_renamed_keyword(:greater_than_or_equal, :gte, false, **sheet, context: "data_bar thresholds", xml: 'val="5" gte="0"/>') { |s, equal| s.conditional_format("A1:A9", data_bar: { thresholds: [{ **limit, **equal }, { type: :max }] }) }
  end

  test "a color scale, a data bar, and an icon set that were read are given to a builder without a warning" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    limits = [{ type: :number, value: 1, greater_than_or_equal: false }, { type: :percent, value: 50 }, { type: :max }]
    define = lambda do |parts|
      lambda do |w|
        w.sheet("S") do |s|
          s.row([1])
          parts.each { |part| s.conditional_format("A1:A9", **part) }
        end
      end
    end
    bytes = Xlsxrb.write(&define.call([{ color_scale: { colors: %w[FF0000 00FF00 0000FF], thresholds: limits } }, { data_bar: { color: "FF0000", thresholds: limits.first(2) } },
                                       { icon_set: { icon_style: :three_flags, thresholds: limits } }]))
    held = lambda do |workbook|
      workbook[0].conditional_formats.map { |rule| { color_scale: rule.color_scale, data_bar: rule.data_bar, icon_set: rule.icon_set }.compact }
    end
    read = held.call(Xlsxrb.load(StringIO.new(bytes)))
    assert_equal("", capture_warnings do
      [Xlsxrb.write(Xlsxrb.build(&define.call(read))), Xlsxrb.write(&define.call(read))].each { |again| assert_equal(read, held.call(Xlsxrb.load(StringIO.new(again)))) }
    end)
  end

  test "pivot_table takes its style as style_info and warns for pivot_table_style" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)

    pivot = { part: "xl/pivotTables/pivotTable1.xml", context: "pivot_table" }
    style = { name: "PivotStyleLight16", show_column_headers: true }
    xml = '<pivotTableStyleInfo name="PivotStyleLight16" showColHeaders="1"/>'
    assert_renamed_keyword(:style_info, :pivot_table_style, style, **pivot, xml: xml) { |s, info| s.pivot_table("S!A1:B2", field_names: %w[a b], row_fields: [0], data_fields: [1], destination: "E1", **info) }
    given = Xlsxrb::Elements::PivotTableStyleInfo.new(**style)
    assert_renamed_keyword(:style_info, :pivot_table_style, given, **pivot, xml: xml) { |s, info| s.pivot_table("S!A1:B2", field_names: %w[a b], row_fields: [0], data_fields: [1], destination: "E1", **info) }
  end

  test "a chart series takes the cells of its bubble sizes as bubble_sizes and warns for bubble_size_ref" do
    options = { part: "xl/charts/chart1.xml", xml: "<c:bubbleSize><c:numRef><c:f>S!$C$1:$C$2</c:f>" }
    assert_renamed_keyword(:bubble_sizes, :bubble_size_ref, "S!$C$1:$C$2", context: "chart series", **options) { |s, sizes| s.chart(:bubble, series: [{ categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2", **sizes }]) }
    assert_renamed_keyword(:bubble_sizes, :bubble_size_ref, "S!$C$1:$C$2", context: "ChartBuilder#series", **options) { |s, sizes| s.chart(:bubble) { |c| c.series(categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2", **sizes) } }
  end

  test "a chart takes the series of a loaded chart without a warning, and their values under the names of their references" do
    define = lambda do |type, series|
      lambda do |w|
        w.sheet("S") do |s|
          [["x", 1, 2], ["y", 3, 4]].each { |row| s.row(row) }
          s.chart(type, series: series)
        end
      end
    end
    line = { name: "S!$B$1", categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2", trendlines: [{ type: :linear, line: { color: "FF0000" } }], line: { color: "00FF00" } }
    { line: line, bubble: { categories: "S!$B$1:$B$2", values: "S!$C$1:$C$2", bubble_sizes: "S!$C$1:$C$2" } }.each do |type, given|
      bytes = Xlsxrb.write(&define.call(type, [given]))
      read = Xlsxrb.load(StringIO.new(bytes))[0].charts[0].series
      # A stream writes the references of a chart without the values of their cells.
      references = ->(series) { series.map { |part| part.reject { |key, _value| key.end_with?("_cache") } } }
      warnings = capture_warnings do
        [Xlsxrb.write(Xlsxrb.build(&define.call(type, read))), Xlsxrb.write(&define.call(type, read))].each do |again|
          assert_equal(references.call(read), references.call(Xlsxrb.load(StringIO.new(again))[0].charts[0].series), type)
        end
      end
      assert_not_include(warnings, "] keyword ")
    end
    { categories_cache: :cat_cache, values_cache: :val_cache, bubble_sizes_cache: :bubble_size_cache }.each do |name, old|
      series = { values: "S!$B$1:$B$2" }
      assert_not_include(capture_warnings { Xlsxrb.build(&define.call(:bubble, [{ **series, name => ["1"] }])) }, "] keyword ")
      assert_include(capture_warnings { Xlsxrb.build(&define.call(:bubble, [{ **series, old => ["1"] }])) }, "keyword #{old.inspect} for chart series is deprecated; use #{name.inspect}. It will be rejected in version 0.4.0.")
    end
  end

  test "pivot_table takes index and type for the items of its fields and warns for x and t" do
    define = lambda do |fields|
      lambda do |w|
        w.sheet("S") do |s|
          [%w[a b], ["x", 1]].each { |row| s.row(row) }
          s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], destination: "E1", fields: fields)
        end
      end
    end
    warned = ->(fields) { capture_warnings { [Xlsxrb.build(&define.call(fields)), Xlsxrb.write(&define.call(fields))] }.scan(/DEPRECATION\] (keyword .*)/).flatten }
    assert_equal([], warned.call([{ items: [{ index: 0 }, { type: :default }] }, {}]))
    messages = [%i[x index], %i[t type]].map { |old, new| "keyword #{old.inspect} for pivot_table fields items is deprecated; use #{new.inspect}. It will be rejected in version 0.4.0." }
    assert_equal(messages * 2, warned.call([{ items: [{ x: 0 }, { t: :default }] }, {}]))
    assert_raise(ArgumentError.new("pivot_table fields items takes :index or :x, not both")) { Xlsxrb.build(&define.call([{ items: [{ x: 0, index: 0 }] }, {}])) }
    # The items of a pivot table that was read have the names of the file.
    read = Xlsxrb.load(StringIO.new(Xlsxrb.write(&define.call([])))).sheet("S").pivot_tables[0].to_h[:fields]
    assert_equal([{ x: nil, t: "default" }], read[0][:items])
    assert_equal([], warned.call(read))
  end

  test "pivot_table takes the settings of its cache in cache and warns for the names with cache in front" do
    settings = {
      save_data: [false, 'saveData="0"'], enable_refresh: [false, 'enableRefresh="0"'], refreshed_by: ["Bot", 'refreshedBy="Bot"'], refreshed_version: [6, 'refreshedVersion="6"'],
      created_version: [5, 'createdVersion="5"'], record_count: [1, 'recordCount="1"'], optimize_memory: [true, 'optimizeMemory="1"']
    }
    definition = lambda do |options|
      lambda do |w|
        w.sheet("S") do |s|
          [%w[a b], ["x", 1]].each { |row| s.row(row) }
          s.pivot_table("S!A1:B2", row_fields: [0], data_fields: [1], destination: "E1", **options)
        end
      end
    end
    files = ->(options) { [Xlsxrb.write(Xlsxrb.build(&definition.call(options))), Xlsxrb.write(&definition.call(options))] }
    warned = ->(&block) { capture_warnings(&block).scan(/DEPRECATION\] (keyword .*)/).flatten }
    settings.each do |key, (value, xml)|
      flat = :"cache_#{key}"
      nested = nil
      assert_equal([], warned.call { nested = files.call(cache: { key => value }) }, key.inspect)
      message = "keyword #{flat.inspect} for pivot_table is deprecated; use cache: { #{key}: }. It will be rejected in version 0.4.0."
      assert_equal([message] * 2, warned.call { assert_equal(nested, files.call(flat => value), key.inspect) })
      nested.each { |bytes| assert_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/pivotCache/pivotCacheDefinition1.xml") }, xml) }
      error = assert_raise(ArgumentError) { without_warnings { files.call(flat => value, cache: { key => value }) } }
      assert_equal("pivot_table takes cache: { #{key}: } or #{flat.inspect}, not both", error.message)
    end
    all = settings.transform_values(&:first)
    assert_equal(all, Xlsxrb.build(&definition.call(cache: all))[0].pivot_tables[0].cache)
    assert_equal(["keyword :save_dat for pivot_table cache is not written to the file. It will be rejected in version 0.4.0."] * 2, warned.call { files.call(cache: { save_dat: false }) })
    assert_match(/pivot_table cache record_count: takes an Integer in .*, got "x"/, capture_warnings { Xlsxrb.build(&definition.call(cache: { record_count: "x" })) }) unless defined?(RBS::Test)

    # The cache of a pivot table that was read holds more than the settings, and counts its own records.
    read = Xlsxrb.load(StringIO.new(files.call(cache: { **all, record_count: 7 })[0]))[0].pivot_tables[0].cache
    assert_equal([7, "worksheet"], read.values_at(:record_count, :source_type))
    again = nil
    assert_equal([], warned.call { again = files.call(cache: read) })
    again.each { |bytes| assert_equal(read.except(:record_count), Xlsxrb.load(StringIO.new(bytes))[0].pivot_tables[0].cache) }
  end

  test "conditional_format takes the standard deviations as standard_deviation and warns for std_dev" do
    xml = '<cfRule type="aboveAverage" priority="1" stdDev="2"/>'
    assert_renamed_keyword(:standard_deviation, :std_dev, 2, context: "conditional_format", part: "xl/worksheets/sheet1.xml", xml: xml) { |s, deviation| s.conditional_format("A1:A9", **deviation) }
    assert_renamed_keyword(:standard_deviation, :std_dev, 2, context: "ConditionalFormatBuilder", part: "xl/worksheets/sheet1.xml", xml: xml) { |s, deviation| s.conditional_format("A1:A9", **deviation) { |rule| rule.priority = 1 } }
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.conditional_format("A1:A9") do |rule|
          assert_equal("", capture_warnings { assert_equal([nil, 2, 2], [rule.standard_deviation, rule.public_send(:standard_deviation=, 2), rule.standard_deviation]) })
          assert_deprecated("ConditionalFormatBuilder#std_dev is deprecated and will be removed in 0.4.0; use standard_deviation.") { assert_equal(2, rule.std_dev) }
          assert_deprecated("ConditionalFormatBuilder#std_dev= is deprecated and will be removed in 0.4.0; use standard_deviation=.") { rule.std_dev = 3 }
          assert_equal(3, rule.standard_deviation)
        end
      end
    end
    rule = built.sheets[0].conditional_formats[0]
    assert_equal([:above_average, 3], [rule.type, rule.standard_deviation])
  end

  test "the DSL takes an index into the styles under a name that spells out the words before _id, and the shortened names warn" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    # Excel does not open a file with an index of a format that is not there.
    sheet = { part: "xl/worksheets/sheet1.xml", strict: false }
    rule = { type: :cell_is, operator: :greater_than, formulas: "1" }
    assert_renamed_keyword(:differential_format_id, :dxf_id, 0, **sheet, context: "conditional_format", xml: 'operator="greaterThan" dxfId="0"') { |s, id| s.conditional_format("A1:A9", **rule, **id) }
    assert_renamed_keyword(:differential_format_id, :dxf_id, 0, **sheet, context: "ConditionalFormatBuilder", xml: 'operator="greaterThan" dxfId="0"') { |s, id| s.conditional_format("A1:A9", **rule, **id) { |cf| cf.priority = 1 } }
    assert_renamed_keyword(:differential_format_id, :dxf_id, 0, **sheet, context: "sort_state conditions", xml: '<sortCondition ref="A1:A2" sortBy="cellColor" dxfId="0"/>') { |s, id| (s.auto_filter = "A1:B2") && s.sort_state("A1:B2", [{ ref: "A1:A2", sort_by: "cellColor", **id }]) }
    assert_renamed_keyword(:differential_format_id, :dxf_id, 0, **sheet, context: "sort_state conditions", xml: '<sortCondition ref="A1:A2" sortBy="cellColor" dxfId="0"/>') { |s, id| (s.auto_filter = "A1:B2") && s.sort_state("A1:B2", conditions: [{ ref: "A1:A2", sort_by: "cellColor", **id }]) }
    assert_renamed_keyword(:number_format_id, :num_fmt_id, 2, context: "pivot_table data_fields", part: "xl/pivotTables/pivotTable1.xml", xml: 'fld="1" subtotal="sum" numFmtId="2"') { |s, id| s.pivot_table("S!A1:B2", field_names: %w[a b], row_fields: [0], data_fields: [{ field: 1, **id }]) }

    table = { part: "xl/tables/table1.xml", strict: false }
    { header_row_differential_format_id: [:header_row_dxf_id, "headerRowDxfId"], data_differential_format_id: [:data_dxf_id, "dataDxfId"],
      totals_row_differential_format_id: [:totals_row_dxf_id, "totalsRowDxfId"] }.each do |new, (old, attribute)|
      xml = %(<tableColumn id="1" name="a" #{attribute}="1"/>)
      assert_renamed_keyword(new, old, 1, **table, context: "table column", xml: xml) { |s, id| s.row(%w[a b]) || s.table("A2:B3", columns: [{ name: "a", **id }, "b"]) }
      assert_renamed_keyword(new, old, 1, **table, context: "TableBuilder#column", xml: xml) { |s, id| s.row(%w[a b]) || s.table("A2:B3") { |t| [t.column("a", **id), t.column("b")] } }
      assert_renamed_keyword(new, old, 1, **table, context: "TableBuilder#column", xml: xml) { |s, id| s.row(%w[a b]) || s.table("A2:B3") { |t| [t.column({ name: "a", **id }), t.column("b")] } }
      assert_renamed_keyword(new, old, 1, **table, context: "TableBuilder#columns=", xml: xml) { |s, id| s.row(%w[a b]) || s.table("A2:B3") { |t| t.columns = [{ name: "a", **id }, "b"] } }
      assert_renamed_keyword(new, old, 1, **table, context: "table column", xml: xml) { |s, id| s.row(%w[a b]) || s.table("A2:B3", columns: [{ name: "a", **id }, "b"]) { |t| t.name = "T" } }
    end

    definition = lambda do |w|
      w.sheet("S") do |s|
        s.row([1])
        # format_id of a conditional format gives way to differential_format_id too.
        assert_deprecated("keyword :format_id for conditional_format is deprecated; use :differential_format_id. It will be rejected in version 0.4.0.") { s.conditional_format("A1:A9", **rule, format_id: 0) }
        assert_deprecated("keyword :format_id for ConditionalFormatBuilder is deprecated; use :differential_format_id. It will be rejected in version 0.4.0.") { s.conditional_format("B1:B9", **rule, format_id: 0) { |cf| cf.priority = 2 } }
        s.conditional_format("C1:C9", **rule) do |cf|
          assert_equal("", capture_warnings { assert_equal([nil, 1, 1], [cf.differential_format_id, cf.public_send(:differential_format_id=, 1), cf.differential_format_id]) })
          assert_deprecated("ConditionalFormatBuilder#dxf_id is deprecated and will be removed in 0.4.0; use differential_format_id.") { assert_equal(1, cf.dxf_id) }
          assert_deprecated("ConditionalFormatBuilder#dxf_id= is deprecated and will be removed in 0.4.0; use differential_format_id=.") { assert_equal(0, cf.public_send(:dxf_id=, 0)) }
        end
      end
    end
    built = Xlsxrb.build(&definition)
    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))
    [built, written].each { |workbook| assert_equal("", capture_warnings { assert_equal([0, 0, 0], workbook.sheets[0].conditional_formats.map(&:differential_format_id)) }) }
  end

  test "writing a background or header image that has a path and no extension names the file as before, without a warning" do
    png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==".unpack1("m0")
    elements = Xlsxrb::Elements
    media = lambda do |background, header|
      sheet = elements::Worksheet.new(name: "S", rows: [], background_image: elements::BackgroundImage.new(**background), header_footer_images: [elements::HeaderFooterImage.new(position: :left_header, **header)])
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write(elements::Workbook.new(sheets: [sheet]))), &:read_all).keys.grep(/media/).sort
    end
    quiet = capture_warnings do
      # The extension of an image without one is taken from its path.
      assert_equal(%w[xl/media/hf_image1.gif xl/media/sheet1_bg.jpeg], media.call({ path: "a.jpeg", data: png }, { path: "x/y.gif", data: png }))
      assert_equal(%w[xl/media/hf_image1.png xl/media/sheet1_bg.png], media.call({ data: png }, { data: png }))
      assert_equal(%w[xl/media/hf_image1.tiff xl/media/sheet1_bg.bmp], media.call({ path: "a.jpeg", extension: "bmp", data: png }, { path: "x/y.gif", extension: "tiff", data: png }))
    end
    assert_equal("", quiet) unless defined?(RBS::Test)
  end

  test "threaded_comment takes created as a Time or a String, and created_at warns" do
    xml = '<threadedComment ref="A1" dT="2026-07-01T09:30:00Z"'
    part = "xl/threadedComments/threadedComment1.xml"
    assert_renamed_keyword(:created, :created_at, "2026-07-01T09:30:00Z", context: "threaded_comment", part: part, xml: xml) { |s, keywords| s.threaded_comment("A1", "note", **keywords) }
    assert_renamed_keyword(:created, :created_at, Time.new(2026, 7, 1, 18, 30, 0, "+09:00"), context: "threaded_comment", part: part, xml: xml) { |s, keywords| s.threaded_comment("A1", "note", **keywords) }

    # A String is written as it is given, and a comment without the keyword gets the time of the call.
    definition = ->(w) { w.sheet("S") { |s| s.row([1]) || s.threaded_comment("A1", "as given", created: "2019-05-14T16:20:26.52") || s.threaded_comment("B1", "now") } }
    before = Time.now.utc.floor
    built = Xlsxrb.build(&definition)
    after = Time.now.utc
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))].each do |workbook|
      given, now = workbook.sheets[0].threaded_comments
      assert_equal(["2019-05-14T16:20:26.52", Time.utc(2019, 5, 14, 16, 20, Rational(2652, 100))], [given.to_h[:created_at], given.created])
      assert_true((before..(after + 5)).cover?(now.created), now.created.inspect)
    end
  end

  test "column and group_columns take the style of a column as column_style, and style warns" do
    write = lambda do |mode, &columns|
      definition = ->(w) { [w.style(:money, number_format: "0.00"), w.sheet("S") { |s| columns.call(s) || s.row([1, 2]) }] }
      bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition)
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }[%r{<cols>.*</cols>}]
    end
    rejected = "is deprecated; use :column_style. It will be rejected in version 0.4.0."
    # Under RBS runtime checks a call inside the library warns for the style name that a column being built holds.
    quiet = ->(warnings) { defined?(RBS::Test) ? assert_not_include(warnings, "keyword") : assert_equal("", warnings) }
    warned = ->(message, &block) { defined?(RBS::Test) ? assert_include(capture_warnings(&block), message) : assert_deprecated(message, &block) }
    %i[build stream].each do |mode|
      styled = write.call(mode) { |s| s.column(1, width: 12, column_style: :money) }
      assert_match(%r{\A<cols><col min="2" max="2" [^>]*style="1"[^>]*></cols>\z}, styled, mode.to_s)
      quiet.call(capture_warnings { assert_equal(styled, write.call(mode) { |s| s.column(1, width: 12, column_style: "money") }) })
      warned.call("keyword :style for column #{rejected}") { assert_equal(styled, write.call(mode) { |s| s.column(1, width: 12, style: :money) }) }
      assert_raise(ArgumentError.new("column takes :column_style or :style, not both")) { without_warnings { write.call(mode) { |s| s.column(1, column_style: :money, style: :money) } } }

      grouped = write.call(mode) { |s| s.group_columns(1, column_style: :money) }
      assert_equal('<cols><col min="2" max="2" outlineLevel="1" style="1"/></cols>', grouped, mode.to_s)
      quiet.call(capture_warnings { assert_equal(grouped, write.call(mode) { |s| s.group_columns(1, column_style: { number_format: "0.00" }) }) })
      warned.call("keyword :style for group_columns #{rejected}") { assert_equal(grouped, write.call(mode) { |s| s.group_columns(1, style: :money) }) }
      assert_raise(ArgumentError.new("group_columns takes :column_style or :style, not both")) { without_warnings { write.call(mode) { |s| s.group_columns(1, column_style: :money, style: :money) } } }
    end
  end

  test "group_rows and group_columns warn for collapsed: true without hidden: true, and hide nothing until 0.4.0" do
    message = lambda do |kind|
      "group_#{kind}(collapsed: true) without hidden: true leaves the #{kind} visible, and will hide them in version 0.4.0. " \
        "Add hidden: true to hide them, or pass collapsed: true to #{kind.chop} for the one that stands for a collapsed group."
    end
    rows = message.call("rows")
    columns = message.call("columns")
    {
      ->(s) { s.group_rows(collapsed: true) { s.row([1]) } } => [[rows], [false]],
      ->(s) { s.group_rows(collapsed: true, hidden: true) { s.row([1]) } } => [[], [true]],
      ->(s) { s.group_rows(hidden: true) { s.group_rows(outline_level: 2, collapsed: true) { s.row([1]) } } } => [[], [true]],
      ->(s) { s.group_rows { s.row([1]) } || s.row([2], collapsed: true) } => [[], [false, false]],
      ->(s) { s.group_columns(1..2, collapsed: true) || s.row([1]) } => [[columns], [false], [false, false]],
      ->(s) { s.group_columns(1..2, collapsed: true, hidden: true) || s.row([1]) } => [[], [false], [true, true]],
      ->(s) { s.group_columns(1, hidden: true) || s.column(2, collapsed: true) || s.row([1]) } => [[], [false], [true, false]]
    }.each do |define, (expected, hidden_rows, hidden_columns)|
      block = ->(w) { w.sheet("S", &define) }
      [-> { Xlsxrb.write(Xlsxrb.build(&block)) }, -> { Xlsxrb.write(&block) }].each do |write|
        bytes = nil
        warnings = capture_warnings { bytes = write.call }
        assert_equal(expected, warnings.scan(/DEPRECATION\] (.*)\n/).flatten.uniq)
        sheet = nil
        assert_equal("", capture_warnings { sheet = Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes)))))[0] })
        assert_equal([hidden_rows, hidden_columns || []], [sheet.rows.map(&:hidden?), sheet.columns.map(&:hidden?)])
      end
    end
    # Rows that are grouped by their index, which a stream does not do.
    built = nil
    assert_deprecated(rows) { built = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) || s.group_rows(0, collapsed: true) } } }
    assert_false(built[0].rows[0].hidden?)
  end

  test "the color :green warns once at each place of a build and a stream that takes it" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    rule = { type: :cell_is, operator: :equal, formulas: ["1"] }
    chart = { type: :column, series: [{ values: "S!$A$1", fill: { color: :green } }] }
    {
      ->(w) { w.style(:a, font_color: :green).then { w.sheet("S") } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.row([1], cell_styles: [{ fill: { foreground_color: :green } }]) } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.tab_color = :green } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", fill_color: :green, **rule) } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.row([1]) || s.conditional_format("A1", font: { color: :green }, **rule) } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.row([1]) || s.chart(**chart) } } => __LINE__,
      ->(w) { w.sheet("S") { |s| s.row([Xlsxrb.rich_text([{ text: "a", font: { color: :green } }])]) } } => __LINE__
    }.each do |define, line|
      [-> { Xlsxrb.write(Xlsxrb.build(&define)) }, -> { Xlsxrb.write(&define) }].each do |write|
        bytes = nil
        warnings = capture_warnings { bytes = write.call }
        assert_match(/\A#{Regexp.escape(__FILE__)}:#{line}: warning: \[Xlsxrb DEPRECATION\] The color :green .*\n\z/, warnings, line.to_s)
        assert_equal("", capture_warnings { Xlsxrb.write(Xlsxrb.load(StringIO.new(bytes))) }, line.to_s)
      end
    end
  end

  test "group_rows and group_columns take outline_level and warn for level" do
    sheet = { scope: :workbook, part: "xl/worksheets/sheet1.xml" }
    assert_renamed_keyword(:outline_level, :level, 2, **sheet, context: "group_rows", xml: '<row r="1" outlineLevel="2">') { |w, level| w.sheet("T") { |s| s.group_rows(**level) { s.row([1]) } } }
    assert_renamed_keyword(:outline_level, :level, 2, **sheet, context: "group_columns", xml: '<col min="2" max="2" outlineLevel="2"/>') { |w, level| w.sheet("T") { |s| s.group_columns(1, **level) } }
    outlines = lambda do |**options|
      define = ->(w) { w.sheet("S") { |s| s.group_columns(1, **options) || s.group_rows(**options) { s.row([1]) } } }
      [Xlsxrb.write(Xlsxrb.build(&define)), Xlsxrb.write(&define)].flat_map do |bytes|
        read = Xlsxrb.load(StringIO.new(bytes))[0]
        [read.columns.map(&:outline_level), read.rows.map(&:outline_level)]
      end
    end
    assert_equal([[1]] * 4, outlines.call)
    assert_equal(outlines.call(outline_level: nil), without_warnings { outlines.call(level: nil) })
    assert_not_include(outlines.call(outline_level: nil).flatten, 1)
    built = ->(**options) { Xlsxrb.build { |w| w.sheet("S") { |s| 2.times { |i| s.row([i]) } && s.group_rows(1, **options) } }[0].rows.map(&:outline_level) }
    assert_equal([nil, 3], built.call(outline_level: 3))
  end

  test "sparkline_group warns for max, min and display_empty, and a table column for data_formula" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    write = ->(mode, definition) { mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition) }
    entry = ->(bytes, name) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry(name).force_encoding(Encoding::UTF_8) } }
    # Under RBS runtime checks a caller in the library is the wrapper of the checks, which is not at the place of the call,
    # and the value objects that the library constructs warn for the keywords they do not have.
    strip = ->(text) { defined?(RBS::Test) ? text.gsub(/^.*?: warning: /, "").gsub(/^\[Xlsxrb DEPRECATION\] unknown keyword: .*\n/, "") : text }
    check = lambda do |definition, read, expected, warnings, label|
      %i[build stream].each do |mode|
        bytes = nil
        got = capture_warnings { bytes = write.call(mode, definition) }
        assert_equal([expected.fetch(mode), strip.call(warnings)], [read.call(bytes), strip.call(got)], "#{mode} #{label}")
      end
    end

    group = ->(keywords) { ->(w) { w.sheet("S") { |s| s.row([1, 2, 3]) || s.sparkline_group(sparklines: [{ formula: "S!A1:C1", sqref: "D1" }], **keywords) } } }
    place = group.source_location.join(":")
    warned = ->(old, new) { "#{place}: warning: [Xlsxrb DEPRECATION] keyword :#{old} for sparkline_group is deprecated; use :#{new}. It will be rejected in version 0.4.0.\n" }
    read_group = ->(bytes) { entry.call(bytes, "xl/worksheets/sheet1.xml")[/<x14:sparklineGroup(?=[ >])[^>]*>/] }
    same = ->(xml) { { build: xml, stream: xml } }
    written = '<x14:sparklineGroup displayEmptyCellsAs="zero" manualMax="9.5" manualMin="-2.5" minAxisType="custom" maxAxisType="custom">'
    check.call(group.call({ manual_max: 9.5, manual_min: -2.5, display_empty_cells_as: :zero }), read_group, same.call(written), "", "the keywords that are written")
    {
      { max: 9.5 } => ['<x14:sparklineGroup manualMax="9.5" maxAxisType="custom">', warned.call(:max, :manual_max)],
      { min: -2.5 } => ['<x14:sparklineGroup manualMin="-2.5" minAxisType="custom">', warned.call(:min, :manual_min)],
      { display_empty: :zero } => ['<x14:sparklineGroup displayEmptyCellsAs="zero">', warned.call(:display_empty, :display_empty_cells_as)]
    }.each do |keywords, (xml, warning)|
      check.call(group.call(keywords), read_group, same.call(xml), warning, keywords.to_s)
    end
    check.call(group.call({ max: 1, manual_max: 9.5 }), read_group, same.call('<x14:sparklineGroup manualMax="9.5" maxAxisType="custom">'), warned.call(:max, :manual_max), "both")

    table = ->(column) { ->(w) { w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", name: "T", columns: [{ name: "a" }, { name: "b", **column }]) } } }
    old = "#{table.source_location.join(":")}: warning: [Xlsxrb DEPRECATION] keyword :data_formula for table column is deprecated; use :calculated_column_formula. It will be rejected in version 0.4.0.\n"
    read_column = ->(bytes) { entry.call(bytes, "xl/tables/table1.xml")[%r{<tableColumn id="2".*?</tableColumn>}] }
    calculated = ->(formula) { %(<tableColumn id="2" name="b"><calculatedColumnFormula>#{formula}</calculatedColumnFormula></tableColumn>) }
    check.call(table.call({ calculated_column_formula: "T[[#This Row],[a]]*2" }), read_column, same.call(calculated.call("T[[#This Row],[a]]*2")), "", "calculated_column_formula")
    check.call(table.call({ data_formula: "1", calculated_column_formula: "2" }), read_column, same.call(calculated.call("2")), old, "both")
    check.call(table.call({ data_formula: "T[[#This Row],[a]]*2" }), read_column, same.call(calculated.call("T[[#This Row],[a]]*2")), old, "data_formula")
  end

  test "table takes its style as style_info, a name or a Hash, and style and the flags next to it warn" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    define = ->(keywords, &block) { ->(w) { w.sheet("S") { |s| s.row(%w[a b]) || s.row([1, 2]) || s.table("A1:B2", name: "T", columns: %w[a b], **keywords, &block) } } }
    place = define.source_location.join(":")
    warned = ->(keyword, replacement) { "#{place}: warning: [Xlsxrb DEPRECATION] keyword :#{keyword} for table is deprecated; use #{replacement}. It will be rejected in version 0.4.0.\n" }
    flag = ->(name) { warned.call(name, "style_info: { #{name}: }") }
    info = Xlsxrb::Elements::TableStyleInfo
    light = '<tableStyleInfo name="TableStyleLight1" showRowStripes="1"/>'
    flagged = '<tableStyleInfo name="TableStyleLight1" showFirstColumn="1" showRowStripes="0"/>'
    old_style = warned.call(:style, ":style_info")
    cases = {
      { style_info: "TableStyleLight1" } => [light, ""],
      { style_info: :TableStyleLight1 } => [light, ""],
      { style_info: { name: "TableStyleLight1", show_first_column: true, show_row_stripes: false } } => [flagged, ""],
      { style_info: info.new(name: "TableStyleLight1", show_first_column: true, show_row_stripes: false) } => [flagged, ""],
      { style_info: { show_last_column: true } } => ['<tableStyleInfo name="TableStyleMedium2" showLastColumn="1" showRowStripes="1"/>', ""],
      # What 0.4.0 rejects is written as before.
      { style: "TableStyleLight1" } => [light, old_style],
      { style: "TableStyleLight1", show_first_column: true, show_row_stripes: false } => [flagged, old_style + flag.call(:show_first_column) + flag.call(:show_row_stripes)],
      { show_last_column: true, show_column_stripes: false } =>
        ['<tableStyleInfo name="TableStyleMedium2" showLastColumn="1" showRowStripes="1" showColumnStripes="0"/>', flag.call(:show_last_column) + flag.call(:show_column_stripes)],
      # A style name has the flags that are given next to it.
      { style_info: "TableStyleLight1", show_first_column: true, show_row_stripes: false } => [flagged, flag.call(:show_first_column) + flag.call(:show_row_stripes)]
    }
    # The signatures take a style name as style, and keywords as Symbols; RBS runtime checks reject the rest first.
    unless defined?(RBS::Test)
      cases[{ style: { name: "TableStyleLight1", show_first_column: true, show_row_stripes: false } }] = [flagged, old_style]
      cases[{ "show_first_column" => true, "style_info" => "TableStyleLight1" }] = [light.sub(" show", ' showFirstColumn="1" show'), flag.call(:show_first_column)]
    end
    read = ->(bytes) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/tables/table1.xml") }[/<tableStyleInfo[^>]*>/] }
    write = ->(mode, definition) { mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition) }
    # Under RBS runtime checks a caller in the library is the wrapper of the checks, which is not at the place of the call,
    # and the value objects that the library constructs warn for the keywords they do not have.
    strip = ->(text) { defined?(RBS::Test) ? text.gsub(/^.*?: warning: /, "").gsub(/^\[Xlsxrb DEPRECATION\] unknown keyword: .*\n/, "") : text }
    check = lambda do |definition, xml, warnings, label|
      %i[build stream].each do |mode|
        bytes = nil
        got = capture_warnings { bytes = write.call(mode, definition) }
        assert_equal([xml, strip.call(warnings)], [read.call(bytes), strip.call(got)], "#{mode} #{label}")
      end
    end
    cases.each { |keywords, (xml, warnings)| check.call(define.call(keywords), xml, warnings, keywords.to_s) }

    # The table of a built workbook holds a style given by name as the one read back does.
    built = Xlsxrb.build(&define.call({ style_info: "TableStyleLight1" }))
    assert_equal(info.new(name: "TableStyleLight1", show_row_stripes: true), built.sheets[0].tables[0].style_info)
    assert_equal(built.sheets[0].tables, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))).sheets[0].tables)

    # A style name is given once. With a Hash as style_info, style is read as in 0.3.3: a stream writes it, and a built workbook does not.
    %i[build stream].each do |mode|
      both = define.call({ style: "TableStyleDark1", style_info: "TableStyleLight1" })
      assert_raise(ArgumentError.new("table takes :style_info or :style, not both")) { without_warnings { write.call(mode, both) } }
      bytes = nil
      got = capture_warnings { bytes = write.call(mode, define.call({ style: "TableStyleDark1", style_info: { name: "TableStyleLight1" } })) }
      assert_equal([mode == :build ? light : light.sub("Light1", "Dark1"), strip.call(old_style)], [read.call(bytes), strip.call(got)], mode.to_s)
    end

    # The block form takes the style the same way.
    check.call(define.call({}) { |t| t.style_info = "TableStyleLight1" }, light, "", "block with a name")
    check.call(define.call({}) { |t| t.style_info = { name: "TableStyleLight1", show_first_column: true, show_row_stripes: false } }, flagged, "", "block with a Hash")
    check.call(define.call({ style_info: "TableStyleDark1" }) { |t| t.style_info = info.new(name: "TableStyleLight1") }, light, "", "block with an element")
    builder = Xlsxrb::TableBuilder.new("A1:B2", style_info: +"TableStyleLight1")
    quiet = capture_warnings do
      assert_equal(["TableStyleLight1", true], [builder.style_info, builder.style_info.frozen?])
      builder.style_info = { name: +"TableStyleDark1" }
      assert_equal([{ name: "TableStyleDark1" }, true], [builder.style_info, Ractor.shareable?(builder.style_info)])
      assert_nil(Xlsxrb::TableBuilder.new.style_info)
    end
    assert_equal("", quiet)
    removed = "is deprecated and will be removed in 0.4.0; use"
    assert_deprecated("TableBuilder#style= #{removed} style_info=.") { builder.style = "TableStyleDark2" }
    assert_deprecated("TableBuilder#style #{removed} style_info.") { assert_equal("TableStyleDark2", builder.style) }
    Xlsxrb::DslHelpers::TABLE_STYLE_FLAGS.each do |name|
      assert_deprecated("TableBuilder##{name}? #{removed} style_info.") { assert_false(builder.public_send(:"#{name}?")) }
      assert_deprecated("TableBuilder##{name}= #{removed} style_info= with a Hash that has #{name}.") { assert_true(builder.public_send(:"#{name}=", true)) }
      assert_true(without_warnings { builder.public_send(:"#{name}?") })
    end
    old_block = define.call({}) { |t| [t.style = "TableStyleLight1", t.show_first_column = true, t.show_row_stripes = false] }
    %i[build stream].each { |mode| assert_equal(flagged, read.call(without_warnings { write.call(mode, old_block) }), mode.to_s) }
  end

  test "sort_state, default_font, pivot_table, and background_image= warn for a keyword that another keyword replaces" do
    png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==".unpack1("m0")
    sheet = "xl/worksheets/sheet1.xml"
    conditions = [{ ref: "A1:A3", descending: true }]
    assert_renamed_keyword(:conditions, :sort_conditions, conditions, context: "sort_state", part: sheet, xml: '<sortCondition ref="A1:A3" descending="1"/>', both: :reads) { |s, keywords| s.sort_state("A1:B3", nil, **keywords) }
    assert_renamed_keyword(:conditions, :sort_conditions, conditions, context: "sort_state", part: sheet, xml: '<sortCondition ref="A1:A3" descending="1"/>', both: :reads) { |s, keywords| s.sort_state = { ref: "A1:B3", **keywords } }
    assert_renamed_keyword(:size, :sz, 14, context: "default_font", part: "xl/styles.xml", xml: '<sz val="14"/>', scope: :workbook, both: :reads) { |w, keywords| w.default_font("Arial", **keywords) }
    assert_renamed_keyword(:size, :sz, 14, context: "default_font", part: "xl/styles.xml", xml: '<sz val="14"/>', scope: :workbook, both: :reads) { |w, keywords| w.default_font({ name: "Arial", **keywords }) }
    assert_renamed_keyword(:destination, :ref, "G3", context: "pivot_table", part: "xl/pivotTables/pivotTable1.xml", xml: '<location ref="G3"', both: :reads) { |s, keywords| s.pivot_table("A1:A1", row_fields: [0], data_fields: [{ field: 0 }], **keywords) }
    assert_renamed_keyword(:data, :file_data, png, context: "background_image", part: sheet, xml: "<picture r:id=", both: :reads) { |s, keywords| s.background_image = keywords }

    # What is given under both keywords is read as before: the pivot table is placed at destination:, and the sort
    # conditions written are those of conditions: in a built workbook and those of sort_conditions: in a stream.
    { build: "B1:B3", stream: "A1:A3" }.each do |mode, written|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row([1])
          s.sort_state("A1:B3", nil, sort_conditions: [{ ref: "A1:A3" }], conditions: [{ ref: "B1:B3" }])
          s.pivot_table("A1:A1", row_fields: [0], data_fields: [{ field: 0 }], ref: "G3", destination: "H4")
        end
      end
      parts = without_warnings { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition)), &:read_all) }
      assert_equal([%(<sortCondition ref="#{written}"/>)], parts[sheet].scan(%r{<sortCondition[^>]*/>}), mode.to_s)
      assert_include(parts["xl/pivotTables/pivotTable1.xml"], '<location ref="H4"', mode.to_s)
    end
    # A sort state that was read, or built, is given back without a warning.
    state = Xlsxrb::Elements::SortState.new(ref: "A1:B3", conditions: conditions)
    assert_equal("", capture_warnings { Xlsxrb.build { |w| w.sheet("S") { |s| (s.sort_state = state) && s.sort_state(sort_method: nil) } } }) unless defined?(RBS::Test)
    assert_raise(ArgumentError.new("unknown keyword: :sort_condition for Xlsxrb::Elements::SortState; did you mean :sort_conditions?")) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sort_state("A1:B3", nil, sort_condition: []) } } }
  end

  test "conditional_format warns for a keyword or a method that another one replaces, and writes what it wrote" do
    omit "Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn as calls from outside do" if defined?(RBS::Test)
    rules = lambda do |mode, &define|
      definition = ->(w) { w.sheet("S") { |s| define.call(s) || s.row([1]) } }
      bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition)
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml").force_encoding(Encoding::UTF_8)[%r{<cfRule.*</cfRule>}] }
    end
    rejected = ->(old, new, context) { "[Xlsxrb DEPRECATION] keyword #{old.inspect} for #{context} is deprecated; use #{new}. It will be rejected in version 0.4.0.\n" }
    # Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn too.
    quiet = ->(&write) { defined?(RBS::Test) ? assert_not_include(capture_warnings(&write), "keyword") : assert_equal("", capture_warnings(&write)) }
    flags = '<iconSet iconSet="3Flags"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>'
    scale = '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale>'
    # The keywords that stay, the keywords that go, what replaces them in the message, and what both write.
    [
      [{ type: :cell_is, operator: :between, formulas: %w[1 2] }, { type: :cell_is, operator: :between, formula: %w[1 2] }, :formula, ":formulas", "<formula>1</formula><formula>2</formula>"],
      [{ type: :expression, formulas: "A1>0" }, { type: :expression, formula: "A1>0" }, :formula, ":formulas", "<formula>A1&gt;0</formula>"],
      [{ type: :color_scale, color_scale: { colors: %w[FF0000 00FF00] } }, { type: :color_scale, colors: %w[FF0000 00FF00] }, :colors, "color_scale: { colors: }", scale],
      [{ type: :icon_set, icon_set: { icon_style: :three_flags } }, { type: :icon_set, icon_style: :three_flags }, :icon_style, "icon_set: { icon_style: }", flags]
    ].each do |kept, gone, keyword, replacement, xml|
      %i[build stream].each do |mode|
        quiet.call { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", **kept) }, xml, "#{mode} #{kept}") }
        { "conditional_format" => ->(s) { s.conditional_format("A1:A9", **gone) }, "ConditionalFormatBuilder" => ->(s) { s.conditional_format("A1:A9", **gone) { |cf| cf.priority = 1 } } }.each do |context, define|
          warnings = capture_warnings { assert_include(rules.call(mode, &define), xml, "#{mode} #{gone}") }
          assert_equal([rejected.call(keyword, replacement, context)], warnings.lines.map { |line| line.sub(/\A.*?: warning: /, "") }.uniq, "#{mode} #{gone}") unless defined?(RBS::Test)
        end
      end
    end
    # The name of the icons inside icon_set:.
    %i[build stream].each do |mode|
      warnings = capture_warnings { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :icon_set, icon_set: { icon_set: :three_flags }) }, flags) }
      assert_equal([rejected.call(:icon_set, ":icon_style", "icon_set")], warnings.lines.map { |line| line.sub(/\A.*?: warning: /, "") }) unless defined?(RBS::Test)
    end
    # The color of a data bar. A stream writes the color given beside the bar as it is given.
    bar = ->(rgb) { %(<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="#{rgb}"/></dataBar>) }
    %i[build stream].each do |mode|
      quiet.call { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :data_bar, data_bar: { color: "FF0000" }) }, bar.call("FFFF0000")) }
      warnings = capture_warnings { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :data_bar, color: "FF0000") }, bar.call("FFFF0000")) }
      assert_equal([rejected.call(:color, "data_bar: { color: }", "conditional_format")], warnings.lines.map { |line| line.sub(/\A.*?: warning: /, "") }) unless defined?(RBS::Test)
    end
    # dxf: warns where font: and fill: take what it holds, and both write one format.
    format = { font: { bold: true }, fill: { pattern_type: :solid, foreground_color: "FFFF00" } }
    %i[build stream].each do |mode|
      quiet.call { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :expression, formulas: "A1>0", **format) }, 'dxfId="0"') }
      warnings = capture_warnings { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :expression, formulas: "A1>0", dxf: format) }, 'dxfId="0"') }
      assert_equal([rejected.call(:dxf, ":font and :fill", "conditional_format")], warnings.lines.map { |line| line.sub(/\A.*?: warning: /, "") }) unless defined?(RBS::Test)
      quiet.call { assert_include(rules.call(mode) { |s| s.conditional_format("A1:A9", type: :expression, formulas: "A1>0", dxf: { border: { left: { style: :thin } } }) }, 'dxfId="0"') }
    end

    # The methods of the block.
    built = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.conditional_format("A1:A9", type: :cell_is, operator: :between) do |cf|
          assert_equal("", capture_warnings { assert_equal([nil, %w[1 2], %w[1 2]], [cf.formulas, cf.public_send(:formulas=, %w[1 2]), cf.formulas]) })
          assert_true(cf.formulas.frozen?)
          assert_deprecated("ConditionalFormatBuilder#formula is deprecated and will be removed in 0.4.0; use formulas.") { assert_nil(cf.formula) }
          assert_deprecated("ConditionalFormatBuilder#formula= is deprecated and will be removed in 0.4.0; use formulas=.") { assert_equal("9", cf.public_send(:formula=, "9")) }
          # What formulas= set is read before what formula= set, as the keywords are.
          assert_equal([%w[1 2], "9"], [cf.formulas, without_warnings { cf.formula }])
        end
        s.conditional_format("B1:B9", type: :expression) do |cf|
          without_warnings { cf.formula = "B1>0" }
          assert_equal("B1>0", cf.formulas)
          assert_equal("", capture_warnings { assert_equal([{ border: {} }, { border: {} }], [cf.public_send(:dxf=, { border: {} }), cf.dxf]) })
        end
        s.conditional_format("C1:C9", type: :color_scale) do |cf|
          assert_deprecated("ConditionalFormatBuilder#colors= is deprecated and will be removed in 0.4.0; use color_scale = { colors: }.") { assert_equal(%w[FF0000], cf.public_send(:colors=, %w[FF0000])) }
          assert_deprecated("ConditionalFormatBuilder#colors is deprecated and will be removed in 0.4.0; use color_scale.") { assert_equal(%w[FF0000], cf.colors) }
        end
        s.conditional_format("D1:D9", type: :data_bar) do |cf|
          assert_deprecated("ConditionalFormatBuilder#color= is deprecated and will be removed in 0.4.0; use data_bar = { color: }.") { assert_equal("FF0000", cf.public_send(:color=, "FF0000")) }
          assert_deprecated("ConditionalFormatBuilder#color is deprecated and will be removed in 0.4.0; use data_bar.") { assert_equal("FF0000", cf.color) }
        end
        s.conditional_format("E1:E9", type: :icon_set) do |cf|
          assert_deprecated("ConditionalFormatBuilder#icon_style= is deprecated and will be removed in 0.4.0; use icon_set = { icon_style: }.") { assert_equal(:three_flags, cf.public_send(:icon_style=, :three_flags)) }
          assert_deprecated("ConditionalFormatBuilder#icon_style is deprecated and will be removed in 0.4.0; use icon_set.") { assert_equal(:three_flags, cf.icon_style) }
        end
      end
    end
    rules = built.sheets[0].conditional_formats
    assert_equal([%w[1 2], ["B1>0"], nil, nil, nil], rules.map(&:formulas))
    assert_equal([["FFFF0000"], "FFFF0000", :three_flags], [rules[2].color_scale[:colors].map(&:rgb), rules[3].data_bar[:color].rgb, rules[4].icon_set[:icon_set]])
  end

  test "calculation_properties and sheet_calculation_properties take full_calculation_on_load, and the calc names warn" do
    book = { context: "calculation_properties", part: "xl/workbook.xml", xml: '<calcPr fullCalcOnLoad="1"/>', scope: :workbook }
    sheet = { context: "sheet_calculation_properties", part: "xl/worksheets/sheet1.xml", xml: '<sheetCalcPr fullCalcOnLoad="1"/>' }
    assert_renamed_keyword(:full_calculation_on_load, :full_calc_on_load, true, **book) { |w, full| w.calculation_properties(**full) }
    assert_renamed_keyword(:full_calculation_on_load, :full_calc_on_load, true, **book, context: "calculation_properties=") { |w, full| w.calculation_properties = full }
    assert_renamed_keyword(:full_calculation_on_load, :full_calc_on_load, true, **sheet) { |s, full| s.sheet_calculation_properties(**full) }
    assert_renamed_keyword(:full_calculation_on_load, :full_calc_on_load, true, **sheet, context: "sheet_calculation_properties=") { |s, full| s.sheet_calculation_properties = full }

    types = Xlsxrb::Elements
    on = [types::CalculationProperties.new(full_calculation_on_load: true), types::SheetCalculationProperties.new(full_calculation_on_load: true)]
    definition = lambda do |owner, proxy|
      lambda do |w|
        # A value object, a String key in a Hash, and the getters are taken without a warning.
        quiet = capture_warnings do
          w.calculation_properties = on[0]
          assert_equal([on[0], true], [w.calculation_properties, w.calculation_properties.full_calculation_on_load?])
          w.calculation_properties = { "full_calculation_on_load" => false }
          assert_nil(w.calculation_properties = nil)
          assert_nil(w.calculation_properties(full_calculation_on_load: true))
          assert_nil(w.calculation_properties = nil)
          assert_equal(types::CalculationProperties.new, w.calculation_properties)
        end
        assert_equal("", quiet) unless defined?(RBS::Test)
        assert_deprecated("#{owner}#calc_properties is deprecated and will be removed in 0.4.0; use calculation_properties.") { assert_nil(w.calc_properties(full_calculation_on_load: true)) }
        assert_deprecated("#{owner}#calc_properties is deprecated and will be removed in 0.4.0; use calculation_properties.") { assert_equal(on[0], w.calc_properties) }
        assert_deprecated("#{owner}#calc_properties= is deprecated and will be removed in 0.4.0; use calculation_properties=.") { assert_nil(w.public_send(:calc_properties=, { full_calculation_on_load: true })) }
        w.sheet("S") do |s|
          s.row([1])
          quiet = capture_warnings do
            assert_equal(on[1], s.public_send(:sheet_calculation_properties=, on[1]))
            assert_equal(on[1], s.sheet_calculation_properties)
            assert_nil(s.public_send(:sheet_calculation_properties=, nil))
            assert_nil(s.sheet_calculation_properties)
            assert_nil(s.sheet_calculation_properties(full_calculation_on_load: false))
            assert_nil(s.public_send(:sheet_calculation_properties=, nil))
          end
          assert_equal("", quiet) unless defined?(RBS::Test)
          assert_deprecated("#{proxy}#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.") { assert_nil(s.sheet_calc_properties(full_calculation_on_load: true)) }
          assert_deprecated("#{proxy}#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.") { assert_equal(on[1], s.sheet_calc_properties) }
          assert_deprecated("#{proxy}#sheet_calc_properties= is deprecated and will be removed in 0.4.0; use sheet_calculation_properties=.") { assert_equal(on[1], s.public_send(:sheet_calc_properties=, on[1])) }
        end
      end
    end
    built = Xlsxrb.build(&definition.call("WorkbookBuilder", "WorksheetBuilder"))
    written = Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition.call("StreamWriter", "StreamWriter::WorksheetProxy"))))
    [built, written].each do |workbook|
      assert_equal("", capture_warnings { assert_equal([on[0], on[1], true], [workbook.calculation_properties, workbook.sheets[0].sheet_calculation_properties, workbook.sheets[0].full_calculation_on_load?]) })
    end

    Xlsxrb.read(StringIO.new(Xlsxrb.write(built))) do |streamed|
      assert_equal("", capture_warnings { assert_equal([on[1], true], [streamed.sheet_calculation_properties, streamed.full_calculation_on_load?]) })
      assert_deprecated("StreamSheet#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.") { assert_equal(on[1], streamed.sheet_calc_properties) }
      assert_deprecated("StreamSheet#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.") { assert_true(streamed.full_calc_on_load?) }
    end
  end

  test "alignment warns for a reading order above 2 and a justify_last_line that is not true or false, and writes them as before" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    {
      { reading_order: 9 } => ["reading_order: 9 for alignment is deprecated; use an Integer in 0..2.", '<alignment readingOrder="9"/>'],
      { justify_last_line: "yes" } => ['justify_last_line: "yes" for alignment is deprecated; use true or false.', '<alignment justifyLastLine="1"/>']
    }.each do |alignment, (message, element)|
      line = nil
      definitions = [
        ->(w) { line = __LINE__ and w.style("s", alignment: alignment) },
        ->(w) { w.style("s") { |style| line = __LINE__ and style.alignment(**alignment) } }
      ]
      definitions.product(%i[build stream]).each do |define, mode|
        definition = lambda do |w|
          define.call(w)
          w.sheet("S") { |s| s.row([1], cell_styles: "s") }
        end
        bytes = nil
        warnings = capture_warnings { bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(&definition)) : Xlsxrb.write(&definition) }

        assert_equal("#{__FILE__}:#{line}: warning: [Xlsxrb DEPRECATION] #{message} It will be rejected in version 0.4.0.\n", warnings, "#{mode} #{alignment}")
        assert_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/styles.xml") }, element)
      end
    end

    definition = lambda do |w|
      w.style("s", alignment: { reading_order: 2, justify_last_line: false, relative_indent: -3 })
      w.style("t") { |style| style.alignment(reading_order: 0, justify_last_line: true, relative_indent: 4) }
      w.sheet("S") { |s| s.row([1, 2], cell_styles: %w[s t]) }
    end
    bytes = nil

    assert_equal("", capture_warnings { bytes = Xlsxrb.write(Xlsxrb.build(&definition)) })
    styles_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/styles.xml") }
    assert_include(styles_xml, '<alignment relativeIndent="-3" readingOrder="2"/>')
    assert_include(styles_xml, '<alignment relativeIndent="4" readingOrder="0" justifyLastLine="1"/>')
  end

  test "settings, rows, and columns reject options of the wrong type or outside their range when built and when streamed" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    modes = { build: ->(&block) { Xlsxrb.build(&block) }, stream: ->(&block) { Xlsxrb.write(&block) } }
    sheet_settings = {
      [:page_setup, { paper_size: :a4 }] => "Invalid paper_size: :a4 (expected an Integer in 0..4294967295)",
      [:page_setup, { scale: 1000 }] => "Invalid scale: 1000 (expected an Integer in 10..400)",
      [:page_setup, { copies: "x" }] => 'Invalid copies: "x" (expected an Integer in 0..4294967295)',
      [:page_margins, { left: "2cm" }] => 'Invalid left: "2cm" (expected a number of at least 0.0)',
      [:header_footer, { odd_header: { left: "L" } }] => "Invalid odd_header: #{{ left: "L" }.inspect} (expected a String)",
      [:print_options, { grid_lines: "false" }] => 'Invalid grid_lines: "false" (expected true or false)',
      [:sheet_view, { zoom_scale: 5000 }] => "Invalid zoom_scale: 5000 (expected an Integer in 10..400)",
      [:sheet_view, { show_grid_lines: "false" }] => 'Invalid show_grid_lines: "false" (expected true or false)',
      [:sheet_format, { outline_level_row: 8 }] => "Invalid outline_level_row: 8 (expected an Integer in 0..7)",
      [:sheet_properties, { published: 1 }] => "Invalid published: 1 (expected true or false)",
      [:sheet_calculation_properties, { full_calculation_on_load: 1 }] => "Invalid full_calc_on_load: 1 (expected true or false)"
    }
    workbook_settings = {
      [:workbook_view, { tab_ratio: 1001 }] => "Invalid tab_ratio: 1001 (expected an Integer in 0..1000)",
      [:workbook_properties, { date1904: "yes" }] => 'Invalid date1904: "yes" (expected true or false)',
      [:calculation_properties, { full_calculation_on_load: 0 }] => "Invalid full_calc_on_load: 0 (expected true or false)"
    }
    modes.each do |mode, run|
      sheet_settings.each do |(name, opts), message|
        assert_raise(ArgumentError.new(message), "#{mode} #{name}") { run.call { |w| w.sheet("S") { |s| s.public_send(name, **opts) } } }
        assert_raise(ArgumentError.new(message), "#{mode} #{name}=") { run.call { |w| w.sheet("S") { |s| s.public_send(:"#{name}=", opts) } } }
      end
      workbook_settings.each do |(name, opts), message|
        assert_raise(ArgumentError.new(message), "#{mode} #{name}") { run.call { |w| w.public_send(name, **opts) } }
        assert_raise(ArgumentError.new(message), "#{mode} #{name}=") { run.call { |w| w.public_send(:"#{name}=", opts) } }
      end
    end

    row_and_column_options = {
      [:row, [[1]], { height: "30" }] => 'Invalid height: "30" (expected a finite number)',
      [:row, [[1]], { hidden: "no" }] => 'Invalid hidden: "no" (expected true or false)',
      [:row, [[1]], { custom_height: 1 }] => "Invalid custom_height: 1 (expected true or false)",
      [:row, [[1]], { collapsed: 0 }] => "Invalid collapsed: 0 (expected true or false)",
      [:row, [[1]], { outline_level: 8 }] => "Invalid outline_level: 8 (expected an Integer in 0..7)",
      [:column, [0], { width: "20" }] => 'Invalid width: "20" (expected a finite number)',
      [:column, [0], { hidden: 0 }] => "Invalid hidden: 0 (expected true or false)",
      [:column, [0], { custom_width: "a" }] => 'Invalid custom_width: "a" (expected true or false)',
      [:column, [0], { best_fit: 1 }] => "Invalid best_fit: 1 (expected true or false)",
      [:column, [0], { collapsed: :a }] => "Invalid collapsed: :a (expected true or false)",
      [:column, [0], { outline_level: -1 }] => "Invalid outline_level: -1 (expected an Integer in 0..7)",
      [:group_columns, [0..1], { outline_level: 8 }] => "Invalid outline_level: 8 (expected an Integer in 0..7)",
      [:group_columns, [0..1], { hidden: "no" }] => 'Invalid hidden: "no" (expected true or false)'
    }
    modes.each do |mode, run|
      row_and_column_options.each do |(name, args, opts), message|
        assert_raise(ArgumentError.new(message), "#{mode} #{name}") { run.call { |w| w.sheet("S") { |s| s.public_send(name, *args, **opts) } } }
      end
      { { outline_level: 8 } => "Invalid outline_level: 8 (expected an Integer in 0..7)", { collapsed: 1 } => "Invalid collapsed: 1 (expected true or false)",
        { hidden: "no" } => 'Invalid hidden: "no" (expected true or false)' }.each do |opts, message|
        assert_raise(ArgumentError.new(message), "#{mode} group_rows") { run.call { |w| w.sheet("S") { |s| s.group_rows(**opts) { s.row([1]) } } } }
      end
    end

    settings = lambda do |s|
      s.page_setup(paper_size: 9, scale: 400, fit_to_width: 0)
      s.page_margins(left: 0.0, top: 1.5)
      s.sheet_view(zoom_scale: 10, zoom_scale_normal: 100, show_grid_lines: false)
      s.sheet_format(outline_level_row: 7, default_row_height: 20.5)
      s.column(0, width: 20, hidden: true, outline_level: 7, best_fit: true)
      s.row([0], height: 30.5, hidden: true, custom_height: true, collapsed: true, outline_level: 7)
      s.group_rows(outline_level: 1, hidden: true) { s.row([0]) }
      s.row([1])
    end
    built = Xlsxrb.build { |w| w.sheet("S", &settings) }
    streamed = Xlsxrb.load(StringIO.new(Xlsxrb.write { |w| w.sheet("S", &settings) }))
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), streamed].each do |workbook|
      sheet = workbook.sheet(0)
      assert_equal([9, 400, 0], [sheet.page_setup.paper_size, sheet.page_setup.scale, sheet.page_setup.fit_to_width])
      assert_equal([0.0, 1.5], [sheet.page_margins.left, sheet.page_margins.top])
      assert_equal([10, 100, false], [sheet.sheet_view.zoom_scale, sheet.sheet_view.zoom_scale_normal, sheet.sheet_view.show_grid_lines?])
      assert_equal([7, 20.5], [sheet.sheet_format.outline_level_row, sheet.sheet_format.default_row_height])
      column = sheet.columns.first
      assert_equal([20.0, true, 7, true], [column.width, column.hidden?, column.outline_level, column.best_fit?])
      first, second = sheet.rows.first(2)
      assert_equal([30.5, true, true, true, 7], [first.height, first.hidden?, first.custom_height?, first.collapsed?, first.outline_level])
      assert_equal([true, 1], [second.hidden?, second.outline_level])
      assert_equal([], workbook.errors)
    end
  end

  test "Xlsxrb.write preserves existing path target when streaming or encrypted write fails" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "existing.xlsx")
      File.binwrite(path, "ORIGINAL")

      assert_raise(RuntimeError) do
        Xlsxrb.write(path) do |w|
          w.sheet("A") do |s|
            s.row([1])
            raise "boom"
          end
        end
      end
      assert_equal("ORIGINAL", File.binread(path))
      assert_equal(["existing.xlsx"], Dir.children(dir))

      assert_raise(RuntimeError) do
        Xlsxrb.write(path, password: "secret", encryption_mode: :agile) do |w|
          w.sheet("A") do |s|
            s.row([1])
            raise "encrypted boom"
          end
        end
      end
      assert_equal("ORIGINAL", File.binread(path))
      assert_equal(["existing.xlsx"], Dir.children(dir))

      # Normal overwrite via String and Pathname replaces content with no leftover temp files.
      Xlsxrb.write(Pathname.new(path)) { |w| w.sheet("A") { |s| s.row(["replaced"]) } }
      assert_equal(["existing.xlsx"], Dir.children(dir))
      assert_equal("replaced", Xlsxrb.load(path).sheet(0)["A1"].value)
    end
  end

  test "Xlsxrb.write preserves existing permissions, respects umask for new files, and writes through symlinks" do
    omit "POSIX file mode and symlink semantics" if Gem.win_platform?

    Dir.mktmpdir do |dir|
      secret_path = File.join(dir, "secret.xlsx")
      File.binwrite(secret_path, "OLD")
      File.chmod(0o600, secret_path)

      wb = Xlsxrb.build { |w| w.sheet("A") { |s| s.row(["built"]) } }
      Xlsxrb.write(secret_path, wb)
      assert_equal(0o600, File.stat(secret_path).mode & 0o777)

      Xlsxrb.write(secret_path) { |w| w.sheet("A") { |s| s.row(["streamed"]) } }
      assert_equal(0o600, File.stat(secret_path).mode & 0o777)

      Xlsxrb.write(secret_path, wb, password: "pw")
      assert_equal(0o600, File.stat(secret_path).mode & 0o777)

      # New file respects umask.
      new_path = File.join(dir, "new.xlsx")
      Xlsxrb.write(new_path, wb)
      assert_equal(0o666 & ~File.umask, File.stat(new_path).mode & 0o777)

      # Temp file is created with 0600 before atomic rename.
      seen_tmp_mode = nil
      Xlsxrb.send(:with_atomic_file_target, secret_path) do |tmp|
        seen_tmp_mode = File.stat(tmp).mode & 0o777
        File.binwrite(tmp, "NEXT")
      end
      assert_equal(0o600, seen_tmp_mode)
      assert_equal("NEXT", File.binread(secret_path))

      # Symlink remains a symlink and its target receives the write and keeps its mode.
      target_path = File.join(dir, "real.xlsx")
      link_path = File.join(dir, "link.xlsx")
      File.binwrite(target_path, "TARGET")
      File.chmod(0o600, target_path)
      File.symlink(target_path, link_path)

      assert_raise(RuntimeError) do
        Xlsxrb.write(link_path) do |w|
          w.sheet("A") do |s|
            s.row([1])
            raise "symlink boom"
          end
        end
      end
      assert_true(File.symlink?(link_path))
      assert_equal("TARGET", File.binread(target_path))

      Xlsxrb.write(link_path, wb)
      assert_true(File.symlink?(link_path))
      assert_equal(target_path, File.readlink(link_path))
      assert_equal(0o600, File.stat(target_path).mode & 0o777)
      assert_equal("built", Xlsxrb.load(target_path).sheet(0)["A1"].value)
    end
  end

  test "Xlsxrb.write succeeds when POSIX symlink, stat, umask, or chmod raise NotImplementedError" do
    Dir.mktmpdir do |dir|
      built_target = File.join(dir, "wasm_built.xlsx")
      stream_target = File.join(dir, "wasm_stream.xlsx")
      lib_dir = File.expand_path("../lib", __dir__)
      script = <<~RUBY
        require "xlsxrb"
        wb = Xlsxrb.build { |w| w.sheet("A") { |s| s.row(["wasm"]) } }

        File.define_singleton_method(:symlink?) { |_p| raise NotImplementedError, "symlink? unimplemented" }
        File.define_singleton_method(:stat) { |_p| raise NotImplementedError, "stat unimplemented" }
        File.define_singleton_method(:umask) { raise NotImplementedError, "umask unimplemented" }
        File.define_singleton_method(:chmod) { |_m, _p| raise NotImplementedError, "chmod unimplemented" }

        Xlsxrb.write(ARGV[0], wb)
        Xlsxrb.write(ARGV[1]) { |w| w.sheet("A") { |s| s.row(["stream"]) } }
      RUBY

      _stdout, stderr, status = Open3.capture3(RbConfig.ruby, "-I", lib_dir, "-e", script, built_target, stream_target)
      assert_true(status.success?, stderr)
      assert_equal("wasm", Xlsxrb.load(built_target).sheet(0)["A1"].value)
      assert_equal("stream", Xlsxrb.load(stream_target).sheet(0)["A1"].value)
    end
  end

  test "Xlsxrb.write succeeds when File.chmod raises Errno::ENOSYS, as on Ruby Wasm" do
    Dir.mktmpdir do |dir|
      target = File.join(dir, "wasm.xlsx")
      script = <<~RUBY
        require "xlsxrb"
        File.define_singleton_method(:chmod) { |_m, _p| raise Errno::ENOSYS }
        Xlsxrb.write(ARGV[0]) { |w| w.sheet("A") { |s| s.row(["wasm"]) } }
      RUBY

      _stdout, stderr, status = Open3.capture3(RbConfig.ruby, "-I", File.expand_path("../lib", __dir__), "-e", script, target)
      assert_true(status.success?, stderr)
      assert_equal(["wasm.xlsx"], Dir.children(dir))
      assert_equal("wasm", Xlsxrb.load(target).sheet(0)["A1"].value)
    end
  end

  test "freeze and split panes keep their top-left cell" do
    pane_tag = ->(data) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_entry("xl/worksheets/sheet1.xml")[/<pane[^>]*>/] }

    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.freeze_pane(row: 1, column: 2, top_left_cell: "D10")
        s.row(%w[a b c])
      end
    end
    assert_equal("D10", built.sheets.first.freeze_pane.top_left_cell)
    data = Xlsxrb.write(built)
    assert_include(pane_tag.call(data), 'topLeftCell="D10"')
    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal([1, 2, "D10"], loaded.sheets.first.freeze_pane.then { |fp| [fp.row, fp.column, fp.top_left_cell] })
    assert_include(pane_tag.call(Xlsxrb.write(loaded)), 'topLeftCell="D10"')

    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S") { |s| s.freeze_pane(row: 1, top_left_cell: "A20") } }
    assert_include(pane_tag.call(io.string), 'topLeftCell="A20"')

    sheet = built.sheets.first.with(freeze_pane: Xlsxrb::Elements::FreezePane.new(row: 2, column: 1, top_left_cell: "C7"))
    assert_include(pane_tag.call(Xlsxrb.write(built.with(sheets: [sheet]))), 'topLeftCell="C7"')

    default = Xlsxrb.build { |b| b.sheet("S") { |s| s.freeze_pane(row: 1, column: 1) } }
    assert_include(pane_tag.call(Xlsxrb.write(default)), 'topLeftCell="B2"')

    split = built.sheets.first.with(freeze_pane: nil, split_pane: Xlsxrb::Elements::SplitPane.new(x_split: 1200, y_split: 600, top_left_cell: "E9"))
    split_data = Xlsxrb.write(built.with(sheets: [split]))
    assert_include(pane_tag.call(split_data), 'topLeftCell="E9"')
    assert_equal("E9", Xlsxrb.load(StringIO.new(split_data)).sheets.first.split_pane.top_left_cell)
  end

  test "workbook protection keeps its password through build, write, and load" do
    built = Xlsxrb.build do |b|
      b.workbook_protection(password: "secret", lock_structure: true)
      b.sheet("S") { |s| s.row([1]) }
    end
    data = Xlsxrb.write(built)
    tag = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/workbook.xml")[/<workbookProtection[^>]*>/] }
    assert_match(/workbookAlgorithmName="SHA-512" workbookHashValue="[^"]+" workbookSaltValue="[^"]+" workbookSpinCount="100000"/, tag.call(data))

    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal(["SHA-512", 100_000, true], [loaded.workbook_protection.algorithm_name, loaded.workbook_protection.spin_count, loaded.workbook_protection.lock_structure?])
    assert_equal(tag.call(data), tag.call(Xlsxrb.write(loaded)))

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.workbook_protection = { legacy_password_hash: "ABCD", lock_windows: true }
      w.sheet("S") { |s| s.row([1]) }
    end
    assert_equal('<workbookProtection workbookPassword="ABCD" lockWindows="1"/>', tag.call(io.string))

    # 4-hex plain-text passwords are always SHA-512 hashed across build and stream (ADR 0031)
    %w[1234 cafe].each do |pw|
      wb_hex = Xlsxrb.build do |w|
        w.workbook_protection(password: pw, lock_structure: true)
        w.sheet("S") do |s|
          s.sheet_protection(password: pw)
          s.protected_range("r", "A1:B2", password: pw)
          s.row([1])
        end
      end
      assert_equal("SHA-512", wb_hex.workbook_protection.algorithm_name)
      assert_nil(wb_hex.workbook_protection.legacy_password_hash)
      assert_equal("SHA-512", wb_hex.sheet(0).sheet_protection.algorithm_name)
      assert_nil(wb_hex.sheet(0).sheet_protection.legacy_password_hash)
      assert_equal("SHA-512", wb_hex.sheet(0).protected_ranges.first.algorithm_name)
      assert_nil(wb_hex.sheet(0).protected_ranges.first.legacy_password_hash)

      stream_bytes = Xlsxrb.write do |w|
        w.workbook_protection(password: pw, lock_structure: true)
        w.sheet("S") do |s|
          s.sheet_protection(password: pw)
          s.protected_range("r", "A1:B2", password: pw)
          s.row([1])
        end
      end
      stream_loaded = Xlsxrb.load(StringIO.new(stream_bytes))
      assert_equal("SHA-512", stream_loaded.workbook_protection.algorithm_name)
      assert_nil(stream_loaded.workbook_protection.legacy_password_hash)
      assert_equal("SHA-512", stream_loaded.sheet(0).sheet_protection.algorithm_name)
      assert_nil(stream_loaded.sheet(0).sheet_protection.legacy_password_hash)
      assert_equal("SHA-512", stream_loaded.sheet(0).protected_ranges.first.algorithm_name)
      assert_nil(stream_loaded.sheet(0).protected_ranges.first.legacy_password_hash)
    end

    # Round-tripping legacy hash models via to_h and assignment does not re-hash
    loaded_legacy = Xlsxrb.load(StringIO.new(io.string))
    rebuilt = Xlsxrb.build do |w|
      w.workbook_protection(**loaded_legacy.workbook_protection.to_h)
      w.sheet("S") do |s|
        s.sheet_protection = Xlsxrb::Elements::SheetProtection.new(legacy_password_hash: "CC3D", sheet: true)
        s.row([1])
      end
    end
    assert_equal("ABCD", rebuilt.workbook_protection.legacy_password_hash)
    assert_nil(rebuilt.workbook_protection.algorithm_name)
    assert_equal("CC3D", rebuilt.sheet(0).sheet_protection.legacy_password_hash)
    assert_nil(rebuilt.sheet(0).sheet_protection.algorithm_name)

    # Empty legacy hashes and old attribute names are rejected
    assert_raise(ArgumentError) { Xlsxrb::Elements::SheetProtection.new(legacy_password_hash: "") }
    assert_raise(ArgumentError) { Xlsxrb::Elements::ProtectedRange.new(legacy_password_hash: "") }
    assert_raise(ArgumentError) { Xlsxrb::Elements::WorkbookProtection.new(legacy_password_hash: "") }
    assert_raise(ArgumentError) { Xlsxrb::Elements::WorkbookProtection.new(legacy_revisions_password_hash: "") }

    unless defined?(RBS::Test)
      assert_match(/use :legacy_password_hash/, assert_raise(ArgumentError) { Xlsxrb::Elements::SheetProtection.new(password: "CC3D") }.message)
      assert_match(/use :legacy_password_hash/, assert_raise(ArgumentError) { Xlsxrb::Elements::ProtectedRange.new(password: "CC3D") }.message)
      assert_match(/use :legacy_password_hash/, assert_raise(ArgumentError) { Xlsxrb::Elements::WorkbookProtection.new(workbook_password: "ABCD") }.message)
      assert_match(/use :legacy_revisions_password_hash/, assert_raise(ArgumentError) { Xlsxrb::Elements::WorkbookProtection.new(revisions_password: "1234") }.message)
    end
  end

  test "filter columns are readable and written from value objects" do
    specs = {
      0 => { type: :filters, values: %w[1 5], blank: true },
      1 => { type: :custom, operator: "greaterThan", val: "2" },
      2 => { type: :custom, filters: [{ operator: "greaterThan", val: "1" }, { operator: "lessThan", val: "9" }], and: true },
      3 => { type: :top10, top: true, percent: false, val: 3 }
    }
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[a b c d])
        s.auto_filter = "A1:D2"
        specs.each { |col, spec| s.filter_column(col, spec) }
      end
    end
    assert_equal(%w[1 5], built.sheets.first.filter_columns[0].filters)
    data = Xlsxrb.write(built)
    auto_filter = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/worksheets/sheet1.xml")[%r{<autoFilter.*?</autoFilter>}m] }

    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal(specs, loaded.sheets.first.filter_columns.transform_values(&:to_spec))
    Xlsxrb.read(StringIO.new(data)) { |sheet| assert_equal(specs, sheet.filter_columns.transform_values(&:to_spec)) }

    from_value_objects = loaded.with(sheets: [loaded.sheets.first.with(unmapped_data: {})])
    assert_equal(auto_filter.call(data), auto_filter.call(Xlsxrb.write(from_value_objects)))
  end

  test "loaded workbooks keep page setup DPI, font vertical alignment, and table column styles" do
    built = Xlsxrb.build do |b|
      b.style(:sup, superscript: true)
      b.sheet("S") do |s|
        s.page_setup(orientation: :landscape, horizontal_dpi: 300, vertical_dpi: 300, page_order: :over_then_down)
        s.row(%w[x], cell_styles: [:sup])
      end
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    setup = loaded.sheets.first.page_setup
    assert_equal([300, 300, :over_then_down], [setup.horizontal_dpi, setup.vertical_dpi, setup.page_order])
    font = loaded.styles.font(loaded.styles.cell_format(loaded.sheets.first.rows.first.cells.first.style_index).font_id)
    assert_equal(:superscript, font.vertical_align)

    again = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded.with(sheets: [loaded.sheets.first.with(unmapped_data: {})]))))
    assert_equal([300, 300], [again.sheets.first.page_setup.horizontal_dpi, again.sheets.first.page_setup.vertical_dpi])
  end

  test "workbooks with rich-text comments are written back with their formatting" do
    loaded = Xlsxrb.load(File.join(__dir__, "fixtures/reader_generated/reader_comment_rich_text_generated_by_sdk.xlsx"))
    comment = loaded.sheets.first.comments.first
    assert_kind_of(Xlsxrb::Elements::RichText, comment.to_h[:text])

    again = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded.with(sheets: [loaded.sheets.first.with(unmapped_data: {})]))))
    written = again.sheets.first.comments.first
    assert_equal(["A1", "TestAuthor", "Important note text"], [written.ref, written.author, written.text.map(&:text).join])
    assert_true(written.text.first.font.bold?)
    assert_equal(comment.text.to_a, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))).sheets.first.comments.first.text.to_a)
  end

  test "a pivot table has a field for each column of its source, and a place for its values, in build and stream" do
    pivot = lambda do |**options|
      sheet = lambda do |w|
        w.sheet("S") do |s|
          [%w[a b c], ["x", 1, 2]].each { |row| s.row(row) }
          s.pivot_table("S!A1:C2", row_fields: [0], **options)
        end
      end
      xml = [Xlsxrb.write(Xlsxrb.build(&sheet)), Xlsxrb.write(&sheet)].map do |bytes|
        %w[pivotTables/pivotTable1 pivotCache/pivotCacheDefinition1 pivotCache/pivotCacheRecords1].map { |part| Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/#{part}.xml") } }
      end
      assert_equal(xml[0], xml[1])
      [xml[0], Xlsxrb.load(StringIO.new(Xlsxrb.write(Xlsxrb.build(&sheet)))).sheet(0).pivot_tables.first]
    end
    (table, cache, records), = pivot.call(data_fields: [{ field: 2 }], items: { 0 => ["x"] })
    assert_match(/<pivotFields count="3">/, table)
    assert_match(/<cacheFields count="3">.*name="a".*name="b".*name="c"/m, cache)
    assert_match(%r{<r><x v="0"/><n v="0"/><n v="0"/></r>}, records)
    { {} => [[0], [-2]], { data_on_rows: true } => [[0, -2], []] }.each do |options, axes|
      _, loaded = pivot.call(data_fields: [1, 2], **options)
      assert_equal(axes, [loaded.row_fields, loaded.column_fields])
    end
  end

  test "pivot tables resolve field names given in field_names" do
    pivot_xml = lambda do |**opts|
      data = Xlsxrb.write(Xlsxrb.build do |b|
        b.sheet("Data") do |s|
          s.row(%w[Region Quarter Sales])
          s.row(["East", "Q1", 10])
          s.pivot_table("Data!A1:C2", destination: "E1", **opts)
        end
      end)
      Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_entry("xl/pivotTables/pivotTable1.xml")
    end

    xml = pivot_xml.call(field_names: %w[Region Quarter Sales], row_fields: ["Region"], column_fields: ["Quarter"],
                         data_fields: [{ field: "Sales", subtotal: :average }, "Sales"])
    assert_match(%r{<rowFields count="1"><field x="0"/></rowFields><colFields count="2"><field x="1"/><field x="-2"/></colFields>}, xml)
    assert_match(%r{<dataField name="Average of Sales" fld="2" subtotal="average"/><dataField name="Sum of Sales" fld="2" subtotal="sum"/>}, xml)
    assert_match(%r{<dataField name="Total" fld="2" subtotal="sum"/>}, pivot_xml.call(row_fields: [0], data_fields: [{ field: 2, name: "Total" }]))

    assert_raise_message(/pivot table field "Regoin" is not in field_names/) do
      pivot_xml.call(field_names: %w[Region Quarter Sales], row_fields: ["Regoin"], data_fields: [{ field: 2 }])
    end
    assert_raise_message(/needs field:/) { pivot_xml.call(field_names: %w[Region Quarter Sales], row_fields: [0], data_fields: [{ name: "Sales" }]) }
  end

  test "pivot_table validates and resolves field names at build time and stream time" do
    assert_raise_message(/pivot table field "Region" is a name; pass field_names:/) do
      Xlsxrb.build do |w|
        w.sheet("Data") { |s| s.pivot_table("Data!A1:B2", row_fields: ["Region"], data_fields: [{ field: 1 }]) }
      end
    end
    assert_raise_message(/pivot table field "Regoin" is not in field_names/) do
      Xlsxrb.build do |w|
        w.sheet("Data") { |s| s.pivot_table("Data!A1:B2", field_names: %w[Region Sales], row_fields: ["Regoin"], data_fields: [{ field: 1 }]) }
      end
    end
    assert_raise_message(/needs field:/) do
      Xlsxrb.build do |w|
        w.sheet("Data") { |s| s.pivot_table("Data!A1:B2", field_names: %w[Region Sales], row_fields: [0], data_fields: [{ name: "Sales" }]) }
      end
    end

    assert_raise_message(/pivot table field "Region" is a name; pass field_names:/) do
      Xlsxrb.write(StringIO.new(+"")) do |w|
        w.sheet("Data") { |s| s.pivot_table("Data!A1:B2", row_fields: ["Region"], data_fields: [{ field: 1 }]) }
      end
    end

    wb = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.pivot_table("Data!A1:B2", field_names: %w[Region Sales], row_fields: ["Region"], data_fields: ["Sales"])
      end
    end
    pt = wb.sheet(0).pivot_tables.first
    assert_equal([0], pt.row_fields)
    assert_equal([Xlsxrb::Elements::PivotDataField.new(field: 1, name: "Sum of Sales", subtotal: :sum)], pt.data_fields)
  end

  test "workbooks loaded with pivot tables are written back" do
    entries = ->(data) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all }
    %w[reader_pivot_table_generated_by_sdk reader_pivot_deep_generated_by_sdk].each do |fixture|
      loaded = Xlsxrb.load(File.join(__dir__, "fixtures/reader_generated/#{fixture}.xlsx"))
      index = loaded.sheets.index { |s| !s.pivot_tables.empty? }
      original = loaded.sheets[index].pivot_tables.first
      written = entries.call(Xlsxrb.write(loaded))
      cache = written["xl/pivotCache/pivotCacheDefinition1.xml"]
      assert_match(%r{<worksheetSource ref="#{original.cache[:source_ref]}" sheet="#{original.cache[:source_sheet]}"/>}, cache, fixture)
      original.cache[:fields].each { |f| assert_include(cache, %(<cacheField name="#{f[:name]}"), fixture) }

      again = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))).sheets[index].pivot_tables.first
      assert_equal(original.to_h.slice(:name, :ref, :row_fields, :column_fields, :data_fields), again.to_h.slice(:name, :ref, :row_fields, :column_fields, :data_fields), fixture)
      assert_equal(original.cache[:fields].map { |f| f[:name] }, again.cache[:fields].map { |f| f[:name] }, fixture)
    end
  end

  test "pivot tables over a table and with typed shared items are written" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table(nil, source_name: "Sales", row_fields: [0], data_fields: [{ field: 1, name: "Sum of Amount" }],
                                field_names: %w[Year Amount], items: { 0 => [2024, 2025, nil], 1 => ["a", true] })
    pt = writer.pivot_tables.first
    cache = writer.send(:generate_pivot_cache_definition_xml, pt, 1)
    assert_include(cache, '<cacheSource type="worksheet"><worksheetSource name="Sales"/></cacheSource>')
    assert_include(cache, '<sharedItems containsString="0" containsBlank="1" containsNumber="1" containsInteger="1" minValue="2024" maxValue="2025" count="3"><n v="2024"/><n v="2025"/><m/></sharedItems>')
    assert_include(cache, '<sharedItems count="2"><s v="a"/><b v="1"/></sharedItems>')
  end

  test "each picture on a sheet gets its own media file" do
    png = File.binread(File.join(__dir__, "../docs/assets/lsp_autocompletion.png"))
    others = [png, "#{png}2".b, "#{png}3".b]
    check = lambda do |data|
      entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all
      assert_equal(%w[xl/media/image1.png xl/media/image2.png xl/media/image3.png], entries.keys.grep(%r{\Axl/media/}).sort)
      targets = entries.select { |name, _| name.start_with?("xl/drawings/_rels/") }.values.join.scan(/Target="([^"]+)"/).flatten
      assert_equal(%w[../media/image1.png ../media/image2.png ../media/image3.png], targets.sort)
      assert_equal(3, Xlsxrb.load(StringIO.new(data)).sheets.sum { |s| s.images.size })
    end
    add_images = lambda do |w|
      w.sheet("A") do |s|
        s.row([1])
        s.image(others[0], extension: "png", from_row: 0)
        s.image(others[1], extension: "png", from_row: 5)
      end
      w.sheet("B") do |s|
        s.row([1])
        s.image(others[2], extension: "png", from_row: 0)
      end
    end
    check.call(Xlsxrb.write(Xlsxrb.build(&add_images)))
    io = StringIO.new
    Xlsxrb.write(io, &add_images)
    check.call(io.string)
  end

  test "streamed sheets link to their own drawings, comments, and tables" do
    png = File.binread(File.join(__dir__, "../docs/assets/lsp_autocompletion.png"))
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      2.times do |i|
        w.sheet("S#{i}") do |s|
          s.row(%w[A B])
          s.row([1, 2])
          s.image(png, extension: "png", from_row: 3 + i)
          s.comment("A1", "note #{i}")
          s.threaded_comment("B1", "thread #{i}", author: "x")
          s.table("A1:B2", name: "Tbl_#{i}", columns: %w[A B])
        end
      end
    end
    rels = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(io.string)).read_entry("xl/worksheets/_rels/sheet2.xml.rels")
    %w[drawings/drawing2.xml comments2.xml threadedComments/threadedComment2.xml tables/table2.xml].each { |part| assert_include(rels, part) }

    sheets = Xlsxrb.load(StringIO.new(io.string)).sheets
    assert_equal([["note 0"], ["note 1"]], sheets.map { |s| s.comments.map { |c| c.text.to_s } })
    assert_equal([["thread 0"], ["thread 1"]], sheets.map { |s| s.threaded_comments.map(&:text) })
    assert_equal([["Tbl_0"], ["Tbl_1"]], sheets.map { |s| s.tables.map(&:name) })
    assert_equal([[3], [4]], sheets.map { |s| s.images.map(&:from_row) })
  end

  test "differential format fonts write sz before color and name" do
    styles = Xlsxrb::Elements::Styles.new(dxfs: [{ font: { bold: true, size: 10, color: "FF9C0006", name: "Cambria" } }])
    writer = Xlsxrb::Ooxml::WorkbookWriter.new(sheets: [{ name: "S", rows: [] }], styles: styles)
    assert_include(writer.send(:build_styles_xml), '<dxf><font><b/><sz val="10"/><color rgb="FF9C0006"/><name val="Cambria"/></font></dxf>')
  end

  test "loaded named cell styles and their base formats are written back" do
    styles_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="15"/><name val="Calibri"/></font></fonts>
        <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
        <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
        <cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>
        <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1" applyFont="1"/></cellXfs>
        <cellStyles count="2"><cellStyle name="Heading 1" xfId="1" builtinId="16"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
      </styleSheet>
    XML
    base = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(Xlsxrb.build { |b| b.sheet("S") { |s| s.row(["x"]) } }))).read_all
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| base.merge("xl/styles.xml" => styles_xml).each { |name, data| zip.add_entry(name, data) } }

    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal([["Heading 1", 1, 16], ["Normal", 0, 0]], loaded.styles.cell_styles.map { |cs| [cs.name, cs.cell_style_format_id, cs.builtin_id] })
    written = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/styles.xml")
    assert_match(%r{<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1"}, written)
    assert_include(written, '<cellStyles count="2"><cellStyle name="Heading 1" xfId="1" builtinId="16"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
  end

  test "loaded charts keep their chart type when written" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[a b])
        s.row([1, 2])
        s.chart(type: :line, series: [{ categories: "S!$A$1:$B$1", values: "S!$A$2:$B$2" }])
      end
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    chart_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/charts/chart1.xml")
    assert_match(%r{<c:plotArea><c:layout/><c:lineChart>}, chart_xml)
  end

  test "a ZIP archive without a workbook part is not read as an empty workbook" do
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |zip|
      zip.add_entry("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
      zip.add_entry("content.xml", "<office:document-content/>")
    end
    assert_raise_message(/not an XLSX workbook/) { Xlsxrb.load(StringIO.new(io.string)) }
    assert_raise_message(/not an XLSX workbook/) { Xlsxrb.read(StringIO.new(io.string)) { |_sheet| nil } }
  end

  test "writing a workbook without sheets raises" do
    assert_raise_message(/at least one sheet/) { Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [])) }
  end

  test "chart display units keep their built-in unit when the label is styled" do
    xml = <<~XML
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:axId val="1"/><c:axId val="2"/></c:barChart>
          <c:valAx><c:axId val="2"/><c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl><c:spPr><a:ln w="19050"/></c:spPr></c:dispUnitsLbl></c:dispUnits></c:valAx>
        </c:plotArea></c:chart>
      </c:chartSpace>
    XML
    listener = Xlsxrb::Ooxml::Reader::ChartTypeListener.new
    parser = REXML::Parsers::SAX2Parser.new(xml)
    parser.listen(listener)
    parser.parse
    assert_equal({ built_in_unit: "thousands", label: { line_width: 1.5 } }, listener.val_axis_disp_units)
  end

  test "chart series write spPr before invertIfNegative, markers, and data points" do
    writer = Xlsxrb::Ooxml::Writer.new
    bar = { type: :bar, series: [{ values: "S!$A$1:$A$2", name: "S!$B$1", fill_color: "FF0000", invert_if_negative: false, data_points: [{ idx: 0, fill_color: "00FF00" }] }] }
    ser = writer.send(:generate_chart_xml, bar)[%r{<c:ser>.*?</c:ser>}m]
    assert_equal(%w[idx order tx spPr invertIfNegative dPt], ser.scan(/<c:(idx|order|tx|spPr|invertIfNegative|dPt|marker)\b/).flatten.uniq)
    line = { type: :line, series: [{ values: "S!$A$1:$A$2", line_color: "FF0000", marker_symbol: "circle", data_points: [{ idx: 0, marker_symbol: "square" }] }] }
    ser = writer.send(:generate_chart_xml, line)[%r{<c:ser>.*?</c:ser>}m]
    assert_equal(%w[idx order spPr marker dPt], ser.scan(/<c:(idx|order|spPr|marker|dPt)\b/).flatten.uniq)
  end

  test "pivot table row and column fields without items get a default item" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4", row_fields: [0], column_fields: [1], data_fields: [{ field: 2, name: "Sum of C" }],
                                           field_names: %w[A B C])
    xml = writer.send(:generate_pivot_table_xml, writer.pivot_tables.first, 1)
    default_items = '<items count="1"><item t="default"/></items>'
    assert_include(xml, %(<pivotField axis="axisRow" showAll="0">#{default_items}</pivotField><pivotField axis="axisCol" showAll="0">#{default_items}</pivotField>))
    assert_include(xml, '<pivotField dataField="1" showAll="0"/>')
  end

  test "loaded tables keep their table style" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[A B])
        s.row([1, 2])
        s.table("A1:B2", name: "StyledTable", columns: %w[A B], style_info: { name: "TableStyleLight9", show_first_column: true })
      end
    end
    data = Xlsxrb.write(built)
    style_tag = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/tables/table1.xml")[/<tableStyleInfo[^>]*>/] }
    assert_equal('<tableStyleInfo name="TableStyleLight9" showFirstColumn="1" showRowStripes="1"/>', style_tag.call(data))

    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal(%w[TableStyleLight9], loaded.sheets.first.tables.map { |t| t.style_info.name })
    Xlsxrb.read(StringIO.new(data)) { |sheet| assert_equal(%w[TableStyleLight9], sheet.tables.map { |t| t.style_info.name }) }
    assert_equal(style_tag.call(data), style_tag.call(Xlsxrb.write(loaded)))
  end

  test "pivot fields without a default subtotal do not list the default item" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4", row_fields: [0], data_fields: [{ field: 2, name: "Sum of C" }], field_names: %w[A B C],
                                           items: { 0 => %w[x y] }, field_attrs: [{ default_subtotal: false }],
                                           first_header_row: 0, first_data_row: 2, first_data_col: 1)
    xml = writer.send(:generate_pivot_table_xml, writer.pivot_tables.first, 1)
    assert_include(xml, '<location ref="E1" firstHeaderRow="0" firstDataRow="2" firstDataCol="1"/>')
    assert_include(xml, '<pivotField axis="axisRow" showAll="0" defaultSubtotal="0"><items count="2"><item x="0"/><item x="1"/></items></pivotField>')
  end

  test "a sheetProtection element without the sheet attribute does not protect the sheet" do
    base = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }))).read_all
    sheet_xml = base["xl/worksheets/sheet1.xml"].sub("</sheetData>", '</sheetData><sheetProtection selectLockedCells="1"/>')
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| base.merge("xl/worksheets/sheet1.xml" => sheet_xml).each { |name, data| zip.add_entry(name, data) } }

    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(false, loaded.sheets.first.sheet_protection.sheet?)
    written = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/worksheets/sheet1.xml")
    assert_equal('<sheetProtection selectLockedCells="1"/>', written[/<sheetProtection[^>]*>/])
  end

  test "fonts keep their family and scheme through load and write" do
    styles_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>
        <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
        <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
        <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
      </styleSheet>
    XML
    base = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }))).read_all
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| base.merge("xl/styles.xml" => styles_xml).each { |name, data| zip.add_entry(name, data) } }

    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal([2, :minor], [loaded.styles.fonts.first.family, loaded.styles.fonts.first.scheme])
    written = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/styles.xml")
    assert_match(%r{<font><sz val="11(\.0)?"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>}, written)
  end

  test "comments shown permanently keep their visibility" do
    vml = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/drawings/vmlDrawing1.vml") }
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[a b])
        s.comment("A1", "shown", visible: true)
        s.comment("B1", "on hover")
      end
    end
    data = Xlsxrb.write(built)
    assert_equal(1, vml.call(data).scan("<x:Visible/>").size)
    assert_equal(%w[visible hidden], vml.call(data).scan(/visibility:(\w+)/).flatten)

    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal({ "A1" => true, "B1" => false }, loaded.sheets.first.comments.to_h { |c| [c.ref, c.visible?] })
    Xlsxrb.read(StringIO.new(data)) { |sheet| assert_equal([true, false], sheet.comments.map(&:visible?)) }
    assert_equal(1, vml.call(Xlsxrb.write(loaded)).scan("<x:Visible/>").size)

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S") do |s|
        s.row(%w[a])
        s.comment("A1", "shown", visible: true)
      end
    end
    assert_include(vml.call(io.string), "<x:Visible/>")
  end

  test "comments keep the position of their box" do
    vml = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/drawings/vmlDrawing1.vml") }
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[a b])
        s.comment("B1", "default box")
      end
    end
    data = Xlsxrb.write(built)
    assert_equal(["<x:Anchor>2, 15, 0, 10, 4, 15, 4, 4</x:Anchor>"], vml.call(data).scan(%r{<x:Anchor>[^<]*</x:Anchor>}))

    loaded = Xlsxrb.load(StringIO.new(data))
    assert_nil(loaded.sheets.first.comments.first.from_column, "the default box reads back as no explicit position")
    moved = loaded.sheets.first.comments.first.with(
      from_column: 5, from_column_offset: 0, from_row: 1, from_row_offset: 0,
      to_column: 7, to_column_offset: 0, to_row: 4, to_row_offset: 0
    )
    rewritten = Xlsxrb.write(loaded.with(sheets: [loaded.sheets.first.with(comments: [moved])]))
    assert_include(vml.call(rewritten), "<x:Anchor>5, 0, 1, 0, 7, 0, 4, 0</x:Anchor>")
    Xlsxrb.read(StringIO.new(rewritten)) do |sheet|
      cm = sheet.comments.first
      assert_equal([5, 0, 1, 0, 7, 0, 4, 0], cm.vml_anchor)
    end

    assert_match(/:from_column/, assert_raise(ArgumentError) { Xlsxrb::Elements::Comment.new(ref: "A1", anchor: [1, 2]) }.message)
    assert_raise(ArgumentError) { Xlsxrb::Elements::Comment.new(ref: "A1", from_column: 1) }
  end

  test "built and loaded fills keep their pattern type" do
    built = Xlsxrb.build do |b|
      b.style(:green, fill_color: "FFC6EFCE")
      b.sheet("S") { |s| s.row(["x"], cell_styles: [:green]) }
    end
    fills = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/styles.xml")[%r{<fills.*?</fills>}] }
    data = Xlsxrb.write(built)
    assert_equal(%w[none gray125 solid], fills.call(data).scan(/patternType="(\w+)"/).flatten)
    assert_equal(fills.call(data), fills.call(Xlsxrb.write(Xlsxrb.load(StringIO.new(data)))))
  end

  test "attribute values with entity references read back decoded" do
    built = Xlsxrb.build do |b|
      b.style(:quoted, number_format: '"Q"0 & "x"')
      b.sheet("R&D") do |s|
        s.row(["a & b"], cell_styles: [:quoted])
        s.row([1])
        s.hyperlink("A1", "https://example.com/?a=1&b=2", tooltip: "x & y")
        s.hyperlink("A2", location: "'R&D'!B1", display: "<go>")
        s.table("A1:A2", name: "AmpTable", columns: ["a & b"])
        s.data_validation("A2", type: :list, list: %w[x z], error_title: '<bad> & "x"')
      end
    end
    data = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(data))
    sheet = loaded.sheets.first
    assert_equal('"Q"0 & "x"', loaded.styles.number_formats.to_h.values.last)
    assert_equal({ "A1" => { url: "https://example.com/?a=1&b=2", tooltip: "x & y" }, "A2" => { display: "<go>", location: "'R&D'!B1" } },
                 sheet.hyperlinks.transform_values(&:to_h))
    assert_equal(["a & b"], sheet.tables.first.columns.map(&:name))
    assert_equal(['<bad> & "x"'], sheet.data_validations.map { |dv| dv.to_h[:error_title] })
    Xlsxrb.read(StringIO.new(data)) { |s| assert_equal("x & y", s.hyperlinks["A1"].tooltip) }

    styles = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/styles.xml")
    assert_include(styles, 'formatCode="&quot;Q&quot;0 &amp; &quot;x&quot;"')
  end

  test "loaded gradient fills are written back" do
    built = Xlsxrb.build do |b|
      b.style(:fade) { |st| st.fill_gradient(type: :linear, degree: 45, stops: [{ position: 0, color: "FFFFFFFF" }, { position: 1, color: "FF4F81BD" }]) }
      b.sheet("S") { |s| s.row(["x"], cell_styles: [:fade]) }
    end
    gradient_xml = ->(d) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(d)).read_entry("xl/styles.xml")[%r{<gradientFill.*?</gradientFill>}] }
    data = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(data))
    gradient = loaded.styles.fills.map(&:gradient).compact.first
    assert_equal([:linear, 45.0, [[0.0, "FFFFFFFF"], [1.0, "FF4F81BD"]]],
                 [gradient.type, gradient.degree, gradient.stops.map { |stop| [stop.position, stop.color.rgb] }])
    assert_match(%r{<gradientFill type="linear" degree="45(\.0)?"><stop position="0(\.0)?"><color rgb="FFFFFFFF"/></stop>}, gradient_xml.call(Xlsxrb.write(loaded)))
  end

  test "gradient fills with nil or empty stops write empty gradientFill elements" do
    wb = Xlsxrb.build do |b|
      b.style(:nil_stops) { |st| st.fill_gradient(type: :linear, degree: 45, stops: nil) }
      b.style(:empty_stops) { |st| st.fill_gradient(type: :linear, degree: 90, stops: []) }
      b.sheet("S") { |s| s.row(%w[a b], cell_styles: %i[nil_stops empty_stops]) }
    end

    data = Xlsxrb.write(wb)
    styles_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_entry("xl/styles.xml")
    assert_match(%r{<gradientFill type="linear" degree="45(?:\.0)?"/>}, styles_xml)
    assert_match(%r{<gradientFill type="linear" degree="90(?:\.0)?"/>}, styles_xml)

    loaded = Xlsxrb.load(StringIO.new(data))
    resaved_styles = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(loaded))).read_entry("xl/styles.xml")
    assert_match(%r{<gradientFill type="linear" degree="45(?:\.0)?"/>}, resaved_styles)
    assert_match(%r{<gradientFill type="linear" degree="90(?:\.0)?"/>}, resaved_styles)
  end

  test "unknown border styles raise" do
    unless defined?(RBS::Test)
      str_error = assert_raise(ArgumentError) { Xlsxrb.build { |b| b.style(:s) { |st| st.border_all = { style: "slantedDashDot" } } } }
      assert_include(str_error.message, 'Invalid border_style: "slantedDashDot"')
      assert_include(str_error.message, "did you mean :slant_dash_dot?")
    end
    error = assert_raise(ArgumentError) { Xlsxrb.build { |b| b.style(:s) { |st| st.border_all = { style: :slanted_dash_dot } } } }
    assert_include(error.message, "Invalid border_style: :slanted_dash_dot")
    assert_include(error.message, "did you mean :slant_dash_dot?")
    assert_raise(ArgumentError) { Xlsxrb.build { |b| b.style(:s) { |st| st.border_left = { style: :wavy } } } }
    built = Xlsxrb.build do |b|
      b.style(:s) { |st| st.border_all = { style: :slant_dash_dot } }
      b.sheet("S") { |s| s.row([1], cell_styles: [:s]) }
    end
    assert_include(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(built))).read_entry("xl/styles.xml"), '<left style="slantDashDot">')
  end

  test "doughnut charts write the first slice angle and hole size" do
    chart_xml = lambda do |**opts|
      built = Xlsxrb.build do |b|
        b.sheet("S") do |s|
          s.row(%w[a b])
          s.row([1, 2])
          s.chart(type: :doughnut, series: [{ categories: "S!$A$1:$B$1", values: "S!$A$2:$B$2" }], **opts)
        end
      end
      Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(built))).read_entry("xl/charts/chart1.xml")
    end
    assert_match(%r{<c:firstSliceAng val="0"/><c:holeSize val="50"/>}, chart_xml.call)
    assert_match(%r{<c:firstSliceAng val="90"/><c:holeSize val="30"/>}, chart_xml.call(first_slice_angle: 90, hole_size: 30))
  end

  test "loaded combo charts preserve per-series chart_type on to_data roundtrip" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row(%w[Cat S1 S2])
        s.row(["A", 10, 20])
        s.row(["B", 30, 40])
        s.chart(type: :combo, title: "Combo") do |c|
          c.series(name: "S1", categories: "S!$A$2:$A$3", values: "S!$B$2:$B$3", type: :bar)
          c.series(name: "S2", categories: "S!$A$2:$A$3", values: "S!$C$2:$C$3", type: :line, secondary_axis: true)
        end
      end
    end

    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    assert_equal(:combo, loaded.sheet(0).charts.first.type)

    resaved = Xlsxrb.write(loaded)
    chart_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(resaved)).read_entry("xl/charts/chart1.xml")
    assert_include(chart_xml, "<c:barChart>")
    assert_include(chart_xml, "<c:lineChart>")

    reloaded = Xlsxrb.load(StringIO.new(resaved))
    reloaded_chart = reloaded.sheet(0).charts.first
    assert_equal(:combo, reloaded_chart.type)
    assert_equal(%i[bar line], reloaded_chart.series.map { |ser| ser[:chart_type] })
  end

  test "sheet tab colors accept color names and hex" do
    tab = lambda do |color|
      built = Xlsxrb.build do |b|
        b.sheet("S") do |s|
          s.row([1])
          s.sheet_properties(tab_color: color)
        end
      end
      Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(built))).read_entry("xl/worksheets/sheet1.xml")[/<tabColor[^>]*>/]
    end
    assert_equal('<tabColor rgb="FFFF0000"/>', tab.call(:red))
    assert_equal('<tabColor rgb="FF00FF00"/>', tab.call(:green))
    assert_equal('<tabColor rgb="FF00FF00"/>', tab.call("#00ff00"))
    assert_equal('<tabColor rgb="FF123456"/>', tab.call("FF123456"))
    assert_raise_message(/invalid color: :redd/) { tab.call(:redd) }
    assert_raise(ArgumentError) { tab.call("green") }
    assert_raise(ArgumentError) { tab.call("GGGGGG") }
  end

  test "page setup omits a DPI of zero" do
    built = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.row([1])
        s.page_setup(horizontal_dpi: 0, vertical_dpi: 600)
      end
    end
    data = Xlsxrb.write(built)
    tag = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_entry("xl/worksheets/sheet1.xml")[/<pageSetup[^>]*>/]
    assert_not_include(tag, "horizontalDpi")
    assert_include(tag, 'verticalDpi="600"')
  end

  test "round-trip preserves numeric types" do
    tmp = Tempfile.new(["numeric_rt", ".xlsx"])
    begin
      cells = [
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 0),
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: -99),
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: 1_000_000),
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 3, value: 1.5)
      ]
      row = Xlsxrb::Elements::Row.new(index: 0, cells: cells)
      ws = Xlsxrb::Elements::Worksheet.new(name: "Numbers", rows: [row])
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

      Xlsxrb.write(tmp.path, wb)
      result = Xlsxrb.load(tmp.path)

      sheet = result.sheet(0)
      assert_equal(0, sheet["A1"]&.value)
      assert_equal(-99, sheet["B1"]&.value)
      assert_equal(1_000_000, sheet["C1"]&.value)
      assert_in_delta(1.5, sheet["D1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "round-trip preserves multiple sheets" do
    tmp = Tempfile.new(["multi_sheet", ".xlsx"])
    begin
      ws1 = Xlsxrb::Elements::Worksheet.new(
        name: "First",
        rows: [Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "sheet1")]
        )]
      )
      ws2 = Xlsxrb::Elements::Worksheet.new(
        name: "Second",
        rows: [Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "sheet2")]
        )]
      )
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])

      Xlsxrb.write(tmp.path, wb)
      result = Xlsxrb.load(tmp.path)

      assert_equal(2, result.sheets.size)
      assert_equal(%w[First Second], result.sheet_names)
      assert_equal("sheet1", result.sheet("First")["A1"]&.value)
      assert_equal("sheet2", result.sheet("Second")["A1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "round-trip preserves boolean values" do
    tmp = Tempfile.new(["bool_rt", ".xlsx"])
    begin
      cells = [
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: true),
        Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: false)
      ]
      row = Xlsxrb::Elements::Row.new(index: 0, cells: cells)
      ws = Xlsxrb::Elements::Worksheet.new(name: "Bool", rows: [row])
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

      Xlsxrb.write(tmp.path, wb)
      result = Xlsxrb.load(tmp.path)

      assert_equal(true, result.sheet(0)["A1"]&.value)
      assert_equal(false, result.sheet(0)["B1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "round-trip preserves empty string" do
    tmp = Tempfile.new(["empty_str", ".xlsx"])
    begin
      cells = [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "")]
      row = Xlsxrb::Elements::Row.new(index: 0, cells: cells)
      ws = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [row])
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

      Xlsxrb.write(tmp.path, wb)
      result = Xlsxrb.load(tmp.path)

      assert_equal("", result.sheet(0)["A1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "round-trip with many rows" do
    tmp = Tempfile.new(["many_rows", ".xlsx"])
    begin
      rows = (0...100).map do |i|
        Xlsxrb::Elements::Row.new(
          index: i,
          cells: [
            Xlsxrb::Elements::Cell.new(row_index: i, column_index: 0, value: i),
            Xlsxrb::Elements::Cell.new(row_index: i, column_index: 1, value: "row#{i}")
          ]
        )
      end
      ws = Xlsxrb::Elements::Worksheet.new(name: "Bulk", rows: rows)
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])

      Xlsxrb.write(tmp.path, wb)
      result = Xlsxrb.load(tmp.path)

      assert_equal(100, result.sheet(0).rows.size)
      assert_equal(0, result.sheet(0)["A1"]&.value)
      assert_equal(99, result.sheet(0)["A100"]&.value)
      assert_equal("row50", result.sheet(0)["B51"]&.value)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.write serializes first-class state, defined_names, comments, and hyperlinks from DOM models" do
    ws = Xlsxrb::Elements::Worksheet.new(
      name: "HiddenSheet",
      state: :hidden,
      comments: [{ ref: "A1", text: "Note on A1", author: "Tester" }],
      hyperlinks: { "B1" => { url: "https://example.com" } }
    )
    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [ws],
      defined_names: [{ name: "MyConstant", value: "'HiddenSheet'!A1", local_sheet_name: "HiddenSheet" }]
    )
    binary = Xlsxrb.write(wb)
    read_wb = Xlsxrb.load(StringIO.new(binary))
    sheet = read_wb.sheets.first

    assert_equal(:hidden, sheet.state)
    assert(sheet.hidden?)
    assert_equal(1, read_wb.defined_names.size)
    assert_equal("MyConstant", read_wb.defined_names.first.name)
    assert_equal("'HiddenSheet'!A1", read_wb.defined_names.first.value)
    assert_not_nil(read_wb.defined_name("MyConstant", scope: "HiddenSheet"))
    assert_equal("Note on A1", sheet.comment("A1").text)
    assert_equal("https://example.com", sheet.hyperlink("B1").url)
  end

  # --- Streaming read via Xlsxrb.read(&block) ---

  test "Xlsxrb.read with block yields rows one at a time" do
    tmp = Tempfile.new(["read_stream_test", ".xlsx"])
    begin
      rows = (0...5).map do |i|
        Xlsxrb::Elements::Row.new(
          index: i, cells: [Xlsxrb::Elements::Cell.new(row_index: i, column_index: 0, value: i * 10)]
        )
      end
      ws = Xlsxrb::Elements::Worksheet.new(name: "Data", rows: rows)
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
      Xlsxrb.write(tmp.path, wb)

      collected = []
      Xlsxrb.read(tmp.path) do |sheet|
        sheet.each do |row|
          assert(row.is_a?(Xlsxrb::StreamRow) || row.is_a?(Xlsxrb::Elements::Row))
          collected << row.cells[0].value
        end
      end

      assert_equal([0, 10, 20, 30, 40], collected)
    ensure
      tmp.close!
    end
  end

  test "StreamRow supports lazy cell streaming via each_cell" do
    wb = Xlsxrb.build do |b|
      b.sheet("Wide") do |s|
        s.row(%w[A B C D E F])
      end
    end
    binary = Xlsxrb.write(wb)

    cells_streamed = []
    Xlsxrb.read(StringIO.new(binary)) do |sheet|
      sheet.each_row do |row|
        assert_kind_of(Xlsxrb::StreamRow, row)
        row.each_cell do |cell|
          cells_streamed << cell.value
        end
      end
    end

    assert_equal(%w[A B C D E F], cells_streamed)
  end

  test "StreamSheet#each_cell streams all cells across rows continuously" do
    wb = Xlsxrb.build do |b|
      b.sheet("Grid") do |s|
        s.row([1, 2])
        s.row([3, 4])
      end
    end
    binary = Xlsxrb.write(wb)

    cells = []
    Xlsxrb.read(StringIO.new(binary)) do |sheet|
      sheet.each_cell do |cell|
        cells << cell.value
      end
    end

    assert_equal([1, 2, 3, 4], cells)
  end

  test "StreamSheet#each_row_values with trim_empty_rows: true omits trailing empty rows" do
    wb = Xlsxrb.build do |b|
      b.sheet("Trimming") do |s|
        s.row(["Header", 100])
        s.row([])
        s.row(["Data", 200])
        s.row([])
        s.row([])
      end
    end
    binary = Xlsxrb.write(wb)

    all_rows = []
    Xlsxrb.read(StringIO.new(binary)) do |sheet|
      sheet.each_row_values { |v| all_rows << v }
    end
    assert_equal([["Header", 100], [], ["Data", 200], [], []], all_rows)

    trimmed_rows = []
    Xlsxrb.read(StringIO.new(binary)) do |sheet|
      sheet.each_row_values(trim_empty_rows: true) { |v| trimmed_rows << v }
    end
    assert_equal([["Header", 100], [], ["Data", 200]], trimmed_rows)
  end

  test "Xlsxrb.read with multiple sheets streaming" do
    tmp = Tempfile.new(["read_multi_sheet", ".xlsx"])
    begin
      ws1 = Xlsxrb::Elements::Worksheet.new(
        name: "First",
        rows: [Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")]
        )]
      )
      ws2 = Xlsxrb::Elements::Worksheet.new(
        name: "Second",
        rows: [Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "B")]
        )]
      )
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws1, ws2])
      Xlsxrb.write(tmp.path, wb)

      sheets_found = []
      Xlsxrb.read(tmp.path) do |sheet|
        sheet.each_row { |row| sheets_found << [sheet.name, row.cells[0].value] }
      end
      assert_equal([%w[First A], %w[Second B]], sheets_found)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.read yields lazy StreamSheets requiring load for random access" do
    wb_data = Xlsxrb.build do |b|
      b.sheet("LazySheet") do |s|
        s.row(%w[Header1 Header2])
        s.row([100, 200])
      end
    end
    binary = Xlsxrb.write(wb_data)

    Xlsxrb.read(StringIO.new(binary)) do |sheet|
      # 1. Sheet is a StreamSheet (O(1) memory)
      assert_kind_of(Xlsxrb::StreamSheet, sheet)

      # 2. Streaming iteration works on StreamSheet without parsing all rows up-front
      streamed_values = []
      sheet.each_row do |row|
        assert_kind_of(Xlsxrb::StreamRow, row)
        streamed_values << row.values
      end
      assert_equal([%w[Header1 Header2], [100, 200]], streamed_values)

      # 3. StreamSheet does not have coordinate random access ([])
      assert_not_respond_to(sheet, :[])

      # 4. Explicit loading into Elements::Worksheet enables random access
      doc_sheet = sheet.load
      assert_kind_of(Xlsxrb::Elements::Worksheet, doc_sheet)
      assert_equal("Header1", doc_sheet["A1"].value)
      assert_equal(200, doc_sheet["B2"].value)
      assert_equal(2, doc_sheet.rows.size)
    end

    # 5. Xlsxrb.load loads all sheets into memory
    loaded_wb = Xlsxrb.load(StringIO.new(binary))
    assert_kind_of(Xlsxrb::Elements::Worksheet, loaded_wb.sheet(0))
    assert_equal("Header1", loaded_wb["LazySheet"]["A1"].value)
  end

  # --- generate ---

  test "Xlsxrb.write creates a valid XLSX" do
    tmp = Tempfile.new(["generate_test", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Output") do |s|
          s.row(%w[Name Score])
          s.row(["Alice", 95])
          s.row(["Bob", 87])
        end
      end

      result = Xlsxrb.load(tmp.path)
      assert_equal(1, result.sheets.size)
      assert_equal("Output", result.sheet(0).name)
      assert_equal(3, result.sheet(0).rows.size)
      assert_equal("Name", result.sheet(0)["A1"]&.value)
      assert_equal(95, result.sheet(0)["B2"]&.value)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.write with multiple sheets" do
    tmp = Tempfile.new(["gen_multi", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Sheet1") { |s| s.row([1, 2, 3]) }
        w.sheet("Sheet2") { |s| s.row([4, 5, 6]) }
      end

      result = Xlsxrb.load(tmp.path)
      assert_equal(2, result.sheets.size)
      assert_equal(1, result.sheet("Sheet1")["A1"]&.value)
      assert_equal(4, result.sheet("Sheet2")["A1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.write without explicit sheet" do
    tmp = Tempfile.new(["gen_implicit", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet { |s| s.row(["auto"]) }
      end

      result = Xlsxrb.load(tmp.path)
      assert_equal("Sheet1", result.sheet(0).name)
      assert_equal("auto", result.sheet(0)["A1"]&.value)
    ensure
      tmp.close!
    end
  end

  test "Xlsxrb.write raises on nil target" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError) { Xlsxrb.write(nil) { |_w| } } # rubocop:disable Lint/EmptyBlock
  end

  test "Xlsxrb.write raises without block" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError) { Xlsxrb.write("/tmp/test.xlsx") }
  end

  test "Xlsxrb.build raises ArgumentError without block" do
    err = assert_raise(ArgumentError) { Xlsxrb.build }
    assert_equal("block is required", err.message)
  end

  test "Xlsxrb.write with booleans and nil" do
    tmp = Tempfile.new(["gen_types", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet { |s| s.row([true, false, nil, "text", 42]) }
      end

      result = Xlsxrb.load(tmp.path)
      row = result.sheet(0).rows[0]
      assert_equal(true, row.cell_at(0).value)
      assert_equal(false, row.cell_at(1).value)
      assert_nil(row.cell_at(2)&.value)
      assert_equal("text", row.cell_at(3).value)
      assert_equal(42, row.cell_at(4).value)
    ensure
      tmp.close!
    end
  end

  # --- Streaming benchmarks ---

  test "read with block processes large file without excessive memory" do
    tmp = Tempfile.new(["large_foreach", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Big") do |s|
          10_000.times do |i|
            s.row([i, "row#{i}", i * 0.5])
          end
        end
      end

      count = 0
      sum = 0
      Xlsxrb.read(tmp.path) do |sheet|
        sheet.each do |row|
          count += 1
          sum += row.cells[0].value.to_i
        end
      end

      assert_equal(10_000, count)
      assert_equal((0...10_000).sum, sum)
    ensure
      tmp.close!
    end
  end

  test "generate can write many rows" do
    tmp = Tempfile.new(["large_gen", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet("Large") do |s|
          10_000.times do |i|
            s.row([i, "data#{i}"])
          end
        end
      end

      result = Xlsxrb.load(tmp.path)
      assert_equal(10_000, result.sheet(0).rows.size)
      assert_equal(0, result.sheet(0)["A1"]&.value)
      assert_equal(9999, result.sheet(0)["A10000"]&.value)
    ensure
      tmp.close!
    end
  end

  # --- Round-trip ---

  test "write then read then write again produces consistent result" do
    tmp1 = Tempfile.new(["rt1", ".xlsx"])
    tmp2 = Tempfile.new(["rt2", ".xlsx"])
    begin
      ws = Xlsxrb::Elements::Worksheet.new(
        name: "RT",
        rows: [
          Xlsxrb::Elements::Row.new(
            index: 0,
            cells: [
              Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A"),
              Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 1)
            ]
          ),
          Xlsxrb::Elements::Row.new(
            index: 1,
            cells: [
              Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "B"),
              Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 1, value: 2)
            ]
          )
        ]
      )
      wb = Xlsxrb::Elements::Workbook.new(sheets: [ws])
      Xlsxrb.write(tmp1.path, wb)

      wb2 = Xlsxrb.load(tmp1.path)
      Xlsxrb.write(tmp2.path, wb2)

      wb3 = Xlsxrb.load(tmp2.path)

      assert_equal("A", wb3.sheet(0)["A1"]&.value)
      assert_equal(1, wb3.sheet(0)["B1"]&.value)
      assert_equal("B", wb3.sheet(0)["A2"]&.value)
      assert_equal(2, wb3.sheet(0)["B2"]&.value)
    ensure
      tmp1.close!
      tmp2.close!
    end
  end

  test "generate then foreach round-trip" do
    tmp = Tempfile.new(["gen_foreach_rt", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.sheet do |s|
          s.row(["x", 1])
          s.row(["y", 2])
          s.row(["z", 3])
        end
      end

      values = []
      Xlsxrb.read(tmp.path) do |sheet|
        sheet.each do |row|
          values << row.values
        end
      end

      assert_equal([["x", 1], ["y", 2], ["z", 3]], values)
    ensure
      tmp.close!
    end
  end

  test "chart works in Streaming generate API" do
    tmp = Tempfile.new(["facade_chart_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Sales") do |s|
        s.row(%w[Month Value])
        s.row(["Jan", 100])
        s.row(["Feb", 200])
        s.chart(type: :column, title: "Sales Data", series: [{ categories: "Sales!$A$2:$A$3", values: "Sales!$B$2:$B$3" }])
      end
    end

    # Use reader to verify the chart was generated
    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("barChart", charts[0][:chart_type])
    assert_equal("Sales Data", charts[0][:title])
  ensure
    tmp&.close
    tmp&.unlink
  end

  test "chart works in In-Memory build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Sales") do |s|
        s.row(%w[Month Value])
        s.row(["Jan", 100])
        s.row(["Feb", 200])
        s.chart(type: :pie, title: "Sales Pie", series: [{ categories: "Sales!$A$2:$A$3", values: "Sales!$B$2:$B$3" }])
      end
    end

    tmp = Tempfile.new(["facade_chart_mem", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    # Use reader to verify the chart was generated
    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("pieChart", charts[0][:chart_type])
    assert_equal("Sales Pie", charts[0][:title])
  ensure
    tmp&.close
    tmp&.unlink
  end

  test "style supports options form in build API" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Styled") do |s|
        s.style("header", bold: true, font_size: 12, font_color: "FF0000FF")
        s.row(%w[Name Score], cell_styles: %w[header header])
      end
    end

    tmp = Tempfile.new(["facade_style_opts", ".xlsx"])
    Xlsxrb.write(tmp.path, workbook)

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    styles = reader.cell_styles
    assert(styles.key?("A1"))
    assert_equal(true, styles["A1"].dig(:font, :bold))
  ensure
    tmp&.close
    tmp&.unlink
  end

  test "chart supports block form in generate API" do
    tmp = Tempfile.new(["facade_chart_block_stream", ".xlsx"])
    Xlsxrb.write(tmp.path) do |w|
      w.sheet("Sales") do |s|
        s.row(%w[Month Value])
        s.row(["Jan", 100])
        s.row(["Feb", 200])
        s.chart do |c|
          c.type = :column
          c.title = "Sales Data"
          c.series(categories: "Sales!$A$2:$A$3", values: "Sales!$B$2:$B$3")
        end
      end
    end

    reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("barChart", charts[0][:chart_type])
    assert_equal("Sales Data", charts[0][:title])
  ensure
    tmp&.close
    tmp&.unlink
  end

  # 3. Workbook#[]
  test "Workbook#[] fetches sheet by index or name" do
    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [
        Xlsxrb::Elements::Worksheet.new(name: "First"),
        Xlsxrb::Elements::Worksheet.new(name: "Second")
      ]
    )

    assert_equal "First", wb[0].name
    assert_equal "Second", wb["Second"].name
    assert_nil wb["Nonexistent"]
  end

  # 4. Hash and Range styling in sheet.row and sheet.column
  test "Hash and Range styling in sheet.row and sheet.column" do
    temp_file = Tempfile.new(["test_styles", ".xlsx"])
    temp_file.close

    Xlsxrb.write(temp_file.path) do |wb|
      wb.style("bold") { |s| s.bold = true }
      wb.style("italic") { |s| s.italic = true }
      wb.style("red") { |s| s.font_color = :red }

      wb.sheet("Test") do |s|
        s.column("A".."B", width: 20)
        s.column(%w[C D], width: 10)
        s.row(
          { "A" => 1, "B" => 2, "C" => 3, "D" => 4 },
          cell_styles: { "A" => "bold", "B".."C" => "italic", "D" => "red" }
        )
      end
    end

    parsed = Xlsxrb.load(temp_file.path)
    sheet = parsed.sheet("Test")

    assert_equal 1, sheet["A1"]&.value
    assert_equal 2, sheet["B1"]&.value
    assert_equal 3, sheet["C1"]&.value
    assert_equal 4, sheet["D1"]&.value
  ensure
    temp_file&.unlink
  end

  # 5. StyleBuilder properties
  test "StyleBuilder option hash configures correctly" do
    sb = Xlsxrb::StyleBuilder.new("test")
    sb.__send__(
      :apply_options_internal!,
      font: { bold: true, color: :red, name: "Arial", size: 14 },
      fill: { foreground_color: :blue },
      border: { all: { style: :thick, color: :black } },
      alignment: { horizontal: :center, vertical: :top, wrap_text: true },
      number_format: "0.00"
    )

    assert_equal true, sb.font_props[:bold]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), sb.font_props[:color]
    assert_equal "Arial", sb.font_props[:name]
    assert_equal 14, sb.font_props[:size]

    assert_equal :solid, sb.fill_props[:pattern_type]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), sb.fill_props[:fg_color]

    assert_equal :thick, sb.border_props[:top][:style]

    assert_equal :center, sb.alignment.horizontal
    assert_equal "0.00", sb.number_format
  end

  test "StyleBuilder DSL configures correctly" do
    sb = Xlsxrb::StyleBuilder.new("test")
    sb.font(bold: true, color: :red)
    sb.fill_color = :blue
    sb.border_all = { style: :thick }
    sb.align_horizontal = :center
    sb.number_format = "0.00"

    assert_equal true, sb.font_props[:bold]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), sb.font_props[:color]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), sb.fill_props[:fg_color]
  end

  test "Xlsxrb.formula returns a formula element" do
    f = Xlsxrb.formula("SUM(A1:A10)")
    assert_instance_of(Xlsxrb::Elements::Formula, f)
    assert_equal("SUM(A1:A10)", f.expression)
    assert_nil(f.cached_value)
    assert_true(f.calculate_always?)
  end

  test "Xlsxrb.array_formula returns an array formula element and serializes in XML" do
    f = Xlsxrb.array_formula("SUM(B1:B10*C1:C10)", ref: "A1:C1", cached_value: 0)
    assert_instance_of(Xlsxrb::Elements::Formula, f)
    assert_equal("SUM(B1:B10*C1:C10)", f.expression)
    assert_equal(:array, f.type)
    assert_equal("A1:C1", f.ref)
    assert_equal(0, f.cached_value)

    # Test serialization in streaming mode
    data = Xlsxrb.write do |w|
      w.sheet("Sheet1") do |s|
        s.row([f])
      end
    end
    xml_content = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(data)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_includes(xml_content, '<f t="array" ref="A1:C1">SUM(B1:B10*C1:C10)</f><v>0</v>')

    # Test serialization in DOM mode
    wb = Xlsxrb.build do |b|
      b.sheet("Sheet1") do |s|
        s.row([f])
      end
    end
    dom_data = Xlsxrb.write(wb)
    dom_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(dom_data)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_includes(dom_xml, '<f t="array" ref="A1:C1">SUM(B1:B10*C1:C10)</f><v>0</v>')
  end

  test "Xlsxrb.rich_text returns a rich text element" do
    rt = Xlsxrb.rich_text(text: "Hello", bold: true)
    assert_instance_of(Xlsxrb::Elements::RichText, rt)
    assert_equal(1, rt.runs.size)
    assert_equal("Hello", rt.runs[0].text)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), rt.runs[0].font)
  end

  test "Xlsxrb.rich_text raises for a run with an unknown key, for String keys, and for font options that no run takes" do
    unknown = "in a rich text run; a run takes :text and :font, and the options of a font go in font:"
    {
      -> { Xlsxrb.rich_text({ text: "x", bold: true }) } => "unknown key :bold #{unknown}",
      -> { Xlsxrb.rich_text("a", { text: "x", "font" => { bold: true } }) } => %(unknown key "font" #{unknown}),
      -> { Xlsxrb.rich_text({ "text" => "x" }) } => 'rich text keys must be Symbols (got "text"); a run is { text: ..., font: { ... } }',
      -> { Xlsxrb.rich_text({ bold: true, "size" => 11 }, "x") } => 'rich text keys must be Symbols (got "size"); a run is { text: ..., font: { ... } }',
      -> { Xlsxrb.rich_text(runs: nil) } => "font options :runs need text: or a single String; give each run its font, or the font of every run as base_font:",
      -> { Xlsxrb.rich_text("a", "b", bold: true, size: 11) } => "font options :bold, :size need text: or a single String; give each run its font, or the font of every run as base_font:"
    }.each do |call, message|
      assert_equal(message, assert_raise(ArgumentError, &call).message)
    end
    # A Hash without :text is still the font of the run after it.
    assert_equal([{ text: "x", font: { bold: true } }], Xlsxrb.rich_text({ bold: true }, "x").runs.map(&:to_h))
    assert_equal([{ text: "a", font: { bold: true } }], Xlsxrb.rich_text("a", bold: true).runs.map(&:to_h))
  end

  test "Xlsxrb.rich_text supports multiple runs" do
    rt = Xlsxrb.rich_text({ text: "A", font: { bold: true } }, { text: "B", font: { italic: true } })
    assert_instance_of(Xlsxrb::Elements::RichText, rt)
    assert_equal(2, rt.runs.size)
    assert_equal("A", rt.runs[0].text)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), rt.runs[0].font)
    assert_equal("B", rt.runs[1].text)
    assert_equal(Xlsxrb::Elements::Font.new(italic: true), rt.runs[1].font)
  end

  test "Xlsxrb.rich_text supports text and font pair arrays" do
    rt = Xlsxrb.rich_text("Normal, ", ["bold text, ", { bold: true }], ["red text", { color: "FF0000" }])
    assert_equal("Normal, bold text, red text", rt.to_s)
    assert_equal(3, rt.runs.size)
    assert_equal("Normal, ", rt.runs[0].text)
    assert_nil(rt.runs[0].font)
    assert_equal("bold text, ", rt.runs[1].text)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), rt.runs[1].font)
    assert_equal("red text", rt.runs[2].text)
    assert_equal(Xlsxrb::Elements::Font.new(color: Xlsxrb::Elements::Color.new(rgb: "FFFF0000")), rt.runs[2].font)
  end

  test "Xlsxrb.rich_text supports alternating format hashes and format objects with to_font_hash" do
    custom_format = Object.new
    def custom_format.to_font_hash
      { italic: true, color: "0000FF" }
    end

    rt = Xlsxrb.rich_text("Normal, ", { bold: true }, "bold text, ", custom_format, "italic blue", ", normal end")
    assert_equal("Normal, bold text, italic blue, normal end", rt.to_s)
    assert_equal(4, rt.runs.size)
    assert_nil(rt.runs[0].font)
    assert_equal(Xlsxrb::Elements::Font.new(bold: true), rt.runs[1].font)
    assert_equal(Xlsxrb::Elements::Font.new(italic: true, color: Xlsxrb::Elements::Color.new(rgb: "FF0000FF")), rt.runs[2].font)
    assert_nil(rt.runs[3].font)
  end

  test "Xlsxrb.rich_text takes the font options of Elements::Font, and superscript: and subscript: as style does" do
    font = Xlsxrb::Elements::Font
    rt = Xlsxrb.rich_text(["x", { bold: true }], ["2", { superscript: true }], { text: "i", font: { subscript: true, italic: true } }, base_font: { size: 11 })
    assert_equal(
      [font.new(bold: true, size: 11), font.new(vertical_align: :superscript, size: 11), font.new(vertical_align: :subscript, italic: true, size: 11)],
      rt.runs.map(&:font)
    )
    assert_equal(font.new(vertical_align: :superscript), Xlsxrb.rich_text("2", superscript: true).runs[0].font)
    assert_equal(font.new(vertical_align: :subscript, bold: true), Xlsxrb.rich_text(text: "2", subscript: true, bold: true).runs[0].font)
    # A run that is given as an element keeps its font, under the base font.
    run = Xlsxrb::Elements::RichTextRun.new(text: "r", font: { color: "FF0000", size: 9 })
    assert_equal([font.new(color: "FF0000", size: 9, bold: true)], Xlsxrb.rich_text(run, base_font: { bold: true, size: 11 }).runs.map(&:font))
    assert_same(run, Xlsxrb.rich_text(run).runs[0])

    error = assert_raise(ArgumentError) { Xlsxrb.rich_text("x", sz: 12) }
    assert_equal("unknown keyword: :sz for Xlsxrb::Elements::Font; use :size", error.message)
    assert_raise(ArgumentError) { Xlsxrb.rich_text(["x", { rgb: "FF0000" }]) }
    assert_raise(ArgumentError) { Xlsxrb.rich_text({ text: "x", font: { theme: 1 } }) }
  end

  test "WorkbookBuilder#workbook_properties configures correctly" do
    wb = Xlsxrb.build do |w|
      w.workbook_properties(code_name: "ThisWorkbook")
      w.sheet("S")
    end
    assert_equal("ThisWorkbook", wb.workbook_properties.code_name)
    assert_raise_message(/\Aunknown keyword: :test_prop for Xlsxrb::Elements::WorkbookProperties/) do
      Xlsxrb.build do |w|
        w.workbook_properties(test_prop: "test_val")
        w.sheet("S")
      end
    end
  end

  test "WorksheetBuilder#auto_filter configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.auto_filter = "A1:B10"
      end
    end
    assert_equal("A1:B10", wb.sheet(0).auto_filter)
    assert_equal({}, wb.sheet(0).unmapped_data)
  end

  test "WorksheetBuilder#freeze_pane configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.freeze_pane(row: 1, column: "B")
      end
    end
    assert_equal({ row: 1, column: 1, state: :frozen, top_left_cell: "B2", active_pane: :bottom_right }, wb.sheet(0).freeze_pane.to_h)
  end

  test "WorksheetBuilder#header_footer configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.header_footer(odd_header: "test")
      end
    end
    assert_equal({ odd_header: "test" }, wb.sheet(0).header_footer.to_h)
  end

  test "a loaded chart keeps the settings of its secondary value axis apart from the primary one" do
    settings = {
      title: { text: "Rate", rotation: 45, fill: { color: "FF0000" }, line: { color: "00FF00", width: 2, dash: :dash }, font: { name: "Arial", size: 1200, bold: true, italic: true, color: "0000FF" } },
      position: :right, major_gridlines: true, minor_gridlines: true, number_format: "0.0", orientation: :max_min, delete: true,
      min: 1.0, max: 9.0, major_unit: 2.0, minor_unit: 1.0, log_base: 10.0, crosses: :min, cross_between: :mid_category,
      major_tick_mark: :cross, minor_tick_mark: :in, tick_label_position: :high, label_rotation: 30,
      font: { name: "Arial", size: 9, bold: true, italic: true, color: "0000FF" }, fill: { color: "FFFF00" }, line: { color: "00FFFF", dash: :dot },
      display_units: { built_in_unit: :thousands, label: { number_format: "0", fill: { color: "FF00FF" }, line: { color: "00FF00", width: 1, dash: :dash }, font: { size: 8 } } }
    }
    series = [{ values: "S!$A$1:$A$3" }, { values: "S!$B$1:$B$3", secondary_axis: true }]
    chart_xml = lambda do |bytes|
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/charts/chart1.xml") }
    end
    [settings, { title: { text: "Rate", fill: { none: true } }, fill: { none: true }, crosses_at: 2.0, display_units: { label: { fill: { none: true } } } }].each do |axis|
      bytes = Xlsxrb.write(Xlsxrb.build do |w|
        w.sheet("S") do |s|
          3.times { |i| s.row([i, i * 2]) }
          s.chart(:line, series: series, secondary_value_axis: axis)
        end
      end)
      written = chart_xml.call(bytes)
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(written, chart_xml.call(Xlsxrb.write(loaded)))
      read = nil
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| read = sheet.charts }
      assert_equal(loaded.sheet("S").charts.map(&:to_h), read.map(&:to_h))
      primary = loaded.sheet("S").charts.first.to_h.select { |key, _| key.start_with?("val_axis_") }
      assert_equal({ val_axis_delete: false, val_axis_orientation: :min_max, val_axis_pos: :left }, primary)
    end
  end

  # Returns the workbook of a sheet S with one chart, whose part is the given plot area, legend, and
  # so on, as Excel writes them.
  def workbook_with_chart(chart, chart_space = "")
    base = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        3.times { |i| s.row([i, i * 2, i * 3]) }
        s.chart(:line, series: [{ values: "S!$A$1:$A$3" }])
      end
    end)
    xml = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' \
          "<c:chart>#{chart}</c:chart>#{chart_space}</c:chartSpace>"
    io = StringIO.new("".b)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(base)) do |zip|
      Xlsxrb::Ooxml::ZipWriter.open(io) do |out|
        zip.entry_names.each { |name| out.add_binary_entry(name, name == "xl/charts/chart1.xml" ? xml.b : zip.read_entry(name).b) }
      end
    end
    io.string
  end

  def chart_part(bytes)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/charts/chart1.xml") }
  end

  def chart_axis(tag, id, crossing, position, settings = "", deleted: 0, scaling: "")
    "<c:#{tag}><c:axId val=\"#{id}\"/><c:scaling><c:orientation val=\"minMax\"/>#{scaling}</c:scaling><c:delete val=\"#{deleted}\"/>" \
      "<c:axPos val=\"#{position}\"/>#{settings}<c:crossAx val=\"#{crossing}\"/></c:#{tag}>"
  end

  def chart_axis_title(text)
    "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>#{text}</a:t></a:r></a:p></c:rich></c:tx></c:title>"
  end

  def chart_group(tag, settings, column, ids, extra = "")
    index = column.ord - "A".ord
    "<c:#{tag}>#{settings}<c:ser><c:idx val=\"#{index}\"/><c:order val=\"#{index}\"/>#{extra}" \
      "<c:val><c:numRef><c:f>S!$#{column}$1:$#{column}$3</c:f></c:numRef></c:val></c:ser>#{ids.map { |id| "<c:axId val=\"#{id}\"/>" }.join}</c:#{tag}>"
  end

  test "a loaded chart has the secondary axis that Excel writes with a second category axis" do
    groups = "#{chart_group("barChart", "", "A", [504, 505])}#{chart_group("lineChart", "", "B", [604, 605])}"
    axes = [
      chart_axis("catAx", 504, 505, "b", chart_axis_title("Month")), chart_axis("valAx", 505, 504, "l", chart_axis_title("Left")),
      chart_axis("valAx", 605, 604, "r", chart_axis_title("Right")),
      chart_axis("catAx", 604, 605, "t", "#{chart_axis_title("Hidden")}<c:txPr><a:bodyPr rot=\"60000\"/></c:txPr>", deleted: 1)
    ].join
    bytes = workbook_with_chart("<c:plotArea><c:layout/>#{groups}#{axes}</c:plotArea>")
    loaded = Xlsxrb.load(StringIO.new(bytes))
    read = nil
    Xlsxrb.read(StringIO.new(bytes)) { |sheet| read = sheet.charts.first }
    [loaded.sheet("S").charts.first, read].each do |chart|
      assert_equal([nil, true], chart.series.map { |series| series[:secondary_axis] })
      assert_nil(chart.title)
      assert_equal({ title: "Month", position: :bottom, delete: false }, chart.category_axis.except(:major_gridlines, :minor_gridlines))
      assert_equal(%w[Left Right], [chart.value_axis, chart.secondary_value_axis].map { |axis| axis[:title] })
      assert_not_include(chart.to_h.keys, :cat_axis_label_rotation)
    end
    written = chart_part(Xlsxrb.write(loaded))
    assert_equal([%w[1 2], %w[4 3]], written.scan(%r{<c:axId val="(\d)"/><c:axId val="(\d)"/></c:(?:bar|line)Chart>}))
    assert_include(written, '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>')
  end

  test "the series on the secondary value axis have a hidden horizontal axis of their own" do
    first = { categories: "S!$A$1:$A$3", values: "S!$A$1:$A$3" }
    second = { **first, values: "S!$B$1:$B$3", secondary_axis: true }
    hidden = '<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="3"/>'
    [
      [:line, {}, {}, {}, %w[catAx catAx]],
      [:line, {}, {}, { category_axis: { type: :date } }, %w[dateAx dateAx]],
      [:scatter, {}, {}, { category_axis: { min: 0.0, max: 9.0 } }, %w[valAx valAx]],
      [:combo, { type: :column }, { type: :scatter }, {}, %w[catAx valAx]],
      [:combo, { type: :scatter }, { type: :column }, {}, %w[valAx catAx]]
    ].each do |type, left, right, options, (across, second_across)|
      bytes = Xlsxrb.write(Xlsxrb.build do |w|
        w.sheet("S") do |s|
          3.times { |i| s.row([i, i * 2]) }
          s.chart(type, series: [{ **first, **left }, { **second, **right }], **options)
        end
      end)
      written = chart_part(bytes)
      assert_equal([%w[1 2], %w[4 3]], written.scan(%r{<c:axId val="(\d)"/><c:axId val="(\d)"/></c:\w+Chart>}))
      assert_equal([[across, "1", "2"], %w[valAx 2 1], %w[valAx 3 4], [second_across, "4", "3"]],
                   written.scan(%r{<c:(\w+Ax)><c:axId val="(\d)"/>.*?<c:crossAx val="(\d)"/>}))
      assert_include(written, "<c:#{second_across}><c:axId val=\"4\"/>#{hidden}</c:#{second_across}>")
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([nil, true], loaded.sheet("S").charts.first.series.map { |series| series[:secondary_axis] })
      assert_equal(written, chart_part(Xlsxrb.write(loaded)))
    end
  end

  test "a chart has only the value axes that its series are drawn on" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    data = { categories: "S!$A$1:$A$3", values: "S!$A$1:$A$3" }
    second = { **data, secondary_axis: true }
    axes = { value_axis: { title: "Left" }, secondary_value_axis: { title: "Right" } }
    left = [%w[catAx 1 2], %w[valAx 2 1]]
    right = [%w[catAx 1 3], %w[valAx 3 1]]
    [
      [:line, [data], left, "Left", /secondary_value_axis for chart without a series with secondary_axis: true/],
      [:line, [second, second], right, "Right", /value_axis for chart whose series all have secondary_axis: true/],
      [:scatter, [second], [%w[valAx 1 3], %w[valAx 3 1]], "Right", /value_axis for chart whose series all have secondary_axis: true/],
      [:combo, [{ **data, type: :pie }, { **second, type: :line }], right, "Right", /value_axis for chart whose series all have secondary_axis: true/]
    ].each do |type, series, written_axes, title, warning|
      definition = lambda do |w|
        w.sheet("S") do |s|
          3.times { |i| s.row([i]) }
          s.chart(type, series: series, **axes)
        end
      end
      bytes = nil
      warnings = capture_warnings { bytes = [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)] }
      assert_equal(2, warnings.lines.size)
      warnings.each_line { |line| assert_match(warning, line) }
      parts = bytes.map { |data_of_file| chart_part(data_of_file) }
      # A stream has no cells to keep a copy of in the series, which come first.
      assert_equal(*parts.map { |part| part[%r{</c:\w+Chart><c:\w+Ax>.*}] })
      assert_equal(written_axes, parts.first.scan(%r{<c:(\w+Ax)><c:axId val="(\d)"/>.*?<c:crossAx val="(\d)"/>}))
      loaded = Xlsxrb.load(StringIO.new(bytes.first))
      assert_equal(title, loaded.sheet("S").charts.first.value_axis[:title])
      assert_nil(loaded.sheet("S").charts.first.secondary_value_axis)
      again = chart_part(Xlsxrb.write(loaded))
      assert_equal(%w[1 2], again.scan(%r{<c:\w+Ax><c:axId val="(\d)"/>}).flatten)
      assert_equal(parts.first[/<c:axPos val="[lr]"/], again[/<c:axPos val="[lr]"/])
      assert_equal(parts.first.scan('<c:crosses val="max"/>'), again.scan('<c:crosses val="max"/>'))
    end
  end

  test "a loaded chart whose value axis has the id 3 has no secondary axis" do
    axes = "#{chart_axis("catAx", 1, 3, "b")}#{chart_axis("valAx", 3, 1, "l", chart_axis_title("V"))}"
    chart = Xlsxrb.load(StringIO.new(workbook_with_chart("<c:plotArea>#{chart_group("barChart", "", "A", [1, 3])}#{axes}</c:plotArea>"))).sheet("S").charts.first
    assert_equal([nil], chart.series.map { |series| series[:secondary_axis] })
    assert_equal("V", chart.value_axis[:title])
    assert_nil(chart.secondary_value_axis)
  end

  test "a loaded scatter or bubble chart has its horizontal value axis as the category axis" do
    horizontal = "#{chart_axis_title("X")}<c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr>"
    second = [chart_axis("valAx", 605, 604, "r", chart_axis_title("Right")), chart_axis("valAx", 604, 605, "t", chart_axis_title("Hidden"), deleted: 1)].join
    axes = "#{chart_axis("valAx", 504, 505, "b", horizontal, scaling: '<c:max val="9"/><c:min val="1"/>')}#{chart_axis("valAx", 505, 504, "l", chart_axis_title("Y"))}"
    %w[scatterChart bubbleChart].each do |type|
      plot = "<c:plotArea>#{chart_group(type, "", "A", [504, 505])}#{axes}</c:plotArea>"
      chart = Xlsxrb.load(StringIO.new(workbook_with_chart(plot))).sheet("S").charts.first
      assert_equal({ title: "X", position: :bottom, max: 9.0, min: 1.0, delete: false }, chart.category_axis.except(:major_gridlines, :minor_gridlines))
      assert_equal({ title: "Y", position: :left, delete: false }, chart.value_axis.except(:major_gridlines, :minor_gridlines))
      assert_nil(chart.secondary_value_axis)
      assert_equal("FF0000", chart.to_h[:cat_axis_fill])

      both = "<c:plotArea>#{chart_group(type, "", "A", [504, 505])}#{chart_group(type, "", "B", [604, 605])}#{axes}#{second}</c:plotArea>"
      chart = Xlsxrb.load(StringIO.new(workbook_with_chart(both))).sheet("S").charts.first
      assert_equal([nil, true], chart.series.map { |series| series[:secondary_axis] })
      assert_equal(%w[X Y Right], [chart.category_axis, chart.value_axis, chart.secondary_value_axis].map { |axis| axis[:title] })
    end
  end

  test "the horizontal axis of a scatter or bubble chart is written as a value axis" do
    tags = lambda do |type, **options|
      definition = ->(w) { w.sheet("S") { |s| 3.times { |i| s.row([i, i * 2]) } && s.chart(type, **options) } }
      [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].map { |bytes| chart_part(bytes) }
    end
    values = { categories: "S!$A$1:$A$3", values: "S!$B$1:$B$3" }
    axis = { min: 0, max: 60, major_unit: 20, minor_unit: 5, number_format: "0.0", title: { text: "X" } }
    %i[scatter bubble].each do |type|
      tags.call(type, series: [values], category_axis: axis).each do |xml|
        horizontal, vertical = xml.scan(%r{<c:valAx>.*?</c:valAx>}m)
        assert_not_include(xml, "<c:catAx>")
        assert_include(horizontal, '<c:axId val="1"/><c:scaling><c:orientation val="minMax"/><c:max val="60"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>')
        assert_match(%r{formatCode="0.0" sourceLinked="0"/><c:crossAx val="2"/><c:majorUnit val="20"/><c:minorUnit val="5"/></c:valAx>\z}, horizontal)
        assert_include(vertical, '<c:axId val="2"/>')
        assert_include(vertical, '<c:crossAx val="1"/>')
      end
    end
    tags.call(:combo, series: [{ **values, type: :scatter }, { **values, type: :line }]).each { |xml| assert_equal(["catAx"], xml.scan(/<c:(catAx|dateAx)>/).flatten) }
    tags.call(:scatter, series: [values], category_axis: { type: :date }).each { |xml| assert_equal(["dateAx"], xml.scan(/<c:(catAx|dateAx)>/).flatten) }
  end

  test "a loaded scatter chart is written back with the settings of its horizontal axis" do
    settings = '<c:crosses val="autoZero"/><c:crossBetween val="midCat"/><c:majorUnit val="2.0"/><c:minorUnit val="1.0"/><c:dispUnits><c:builtInUnit val="thousands"/>' \
               '<c:dispUnitsLbl><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dispUnitsLbl></c:dispUnits>'
    axes = [chart_axis("valAx", 504, 505, "b"), chart_axis("valAx", 505, 504, "l")].map { |axis| axis.sub("</c:valAx>", "#{settings}</c:valAx>") }.join
    bytes = workbook_with_chart("<c:plotArea>#{chart_group("scatterChart", "", "A", [504, 505])}#{axes}</c:plotArea>")
    loaded = Xlsxrb.load(StringIO.new(bytes))
    written = chart_part(Xlsxrb.write(loaded))
    assert_equal([[%w[1 2], settings], [%w[2 1], settings]], written.scan(%r{<c:valAx><c:axId val="(\d)"/>.*?<c:crossAx val="(\d)"/>(.*?)</c:valAx>}).map { |id, crossing, rest| [[id, crossing], rest] })
    options = loaded.sheet("S").charts.first.to_h
    assert_equal(%i[mid_cat thousands], [options[:cat_axis_cross_between], options.dig(:cat_axis_disp_units, :built_in_unit)])
  end

  test "a loaded chart keeps the data labels of a series, of a group of series, and of the chart apart" do
    shown = '<c:dLbls><c:dLblPos val="t"/><c:showVal val="1"/></c:dLbls>'
    hidden = '<c:dLbls><c:showVal val="0"/></c:dLbls>'
    none = '<c:dLbls><c:delete val="1"/></c:dLbls>'
    one = '<c:dLbls><c:dLbl><c:idx val="1"/><c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>'
    series = ->(index, labels) { "<c:ser><c:idx val=\"#{index}\"/><c:order val=\"#{index}\"/>#{labels}<c:val><c:numRef><c:f>S!$A$1:$A$3</c:f></c:numRef></c:val></c:ser>" }
    group = ->(type, first, own, common) { "<c:#{type}>#{own.each_with_index.map { |labels, index| series.call(first + index, labels) }.join}#{common}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:#{type}>" }
    axes = "#{chart_axis("catAx", 1, 2, "b")}#{chart_axis("valAx", 2, 1, "l")}"
    held = { shown => { position: :top, show_val: true }, hidden => { show_val: false }, one => { labels: [{ idx: 1, show_val: true }], show_val: false } }
    # The labels of the series and of each group, those the chart has, those each series holds, and
    # those each series is written with.
    [
      [[["", shown], ""], nil, [nil, shown], [nil, shown]],
      [[["", one], hidden], hidden, [nil, one], [hidden, one]],
      [[[shown, shown], ""], shown, [shown, shown], [shown, shown]],
      [[["", ""], shown], shown, [nil, nil], [shown, shown]],
      [[["", none], shown], nil, [shown, nil], [shown, nil]],
      [[[shown, none], ""], nil, [shown, nil], [shown, nil]],
      [[["", shown], none], nil, [nil, shown], [nil, shown]],
      [[["", ""], ""], nil, [nil, nil], [nil, nil]],
      [[[""], hidden], [[""], shown], nil, [hidden, shown], [hidden, shown]],
      [[[""], hidden], [[one], ""], nil, [hidden, one], [hidden, one]],
      [[[""], hidden], [["", hidden], hidden], hidden, [nil, nil, hidden], [hidden, hidden, hidden]],
      [[[""], ""], [["", shown], ""], nil, [nil, nil, shown], [nil, nil, shown]]
    ].each do |*groups, chart_labels, series_labels, written|
      first = 0
      plot = groups.zip(%w[lineChart barChart]).map do |(own, common), type|
        group.call(type, first, own, common).tap { first += own.size }
      end
      bytes = workbook_with_chart("<c:plotArea>#{plot.join}#{axes}</c:plotArea>")
      loaded = Xlsxrb.load(StringIO.new(bytes))
      read = nil
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| read = sheet.charts.first }
      [loaded.sheet("S").charts.first, read].each do |chart|
        assert_equal(held[chart_labels], chart.to_h[:data_labels], groups.inspect)
        assert_equal(held.values_at(*series_labels), chart.series.map { |item| item[:data_labels] }, groups.inspect)
      end
      parts = chart_part(Xlsxrb.write(loaded)).scan(%r{<c:ser>.*?</c:ser>}).map { |text| text[%r{<c:dLbls>.*</c:dLbls>}] }
      assert_equal(written, parts, groups.inspect)
    end
  end

  test "a loaded chart has a legend when the file has one" do
    plot = "<c:plotArea>#{chart_group("barChart", "", "A", [1, 2])}#{chart_axis("catAx", 1, 2, "b")}#{chart_axis("valAx", 2, 1, "l")}</c:plotArea>"
    font = '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr>'
    {
      "" => [nil, false, nil],
      "<c:legend/>" => [nil, {}, '<c:legend><c:legendPos val="r"/></c:legend>'],
      '<c:legend><c:legendPos val="t"/></c:legend>' => [:top, { position: :top }, '<c:legend><c:legendPos val="t"/></c:legend>'],
      "<c:legend>#{font}</c:legend>" => [nil, { font: { size: 9.0 } }, %r{\A<c:legend><c:legendPos val="r"/>.*sz="900"}]
    }.each do |legend, (position, held, written)|
      bytes = workbook_with_chart("#{plot}#{legend}")
      loaded = Xlsxrb.load(StringIO.new(bytes))
      read = nil
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| read = sheet.charts.first }
      [loaded.sheet("S").charts.first, read].each do |chart|
        assert_equal(held, chart.to_h[:legend], legend)
        assert_equal([held == false, position], [chart.legend.nil?, chart.legend&.position], legend)
      end
      part = chart_part(Xlsxrb.write(loaded))[%r{<c:legend>.*</c:legend>}]
      written.is_a?(Regexp) ? assert_match(written, part) : assert_equal(written, part, legend)
    end
  end

  test "a loaded chart keeps the layout of each of its parts apart" do
    place = ->(x) { { x_mode: :edge, y_mode: :edge, x: x, y: 0.2, width: 0.5, height: 0.4 } }
    bytes = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        3.times { |i| s.row([i, i * 2]) }
        s.chart(
          :line,
          title: { text: "T", layout: place.call(0.01) }, legend: { position: :right, layout: place.call(0.02) }, plot_area: { layout: place.call(0.03) },
          category_axis: { title: { text: "C", layout: place.call(0.04) } }, value_axis: { title: { text: "V", layout: place.call(0.05) } },
          secondary_value_axis: { title: { text: "W", layout: place.call(0.06) } },
          series: [
            { values: "S!$A$1:$A$3", trendlines: [{ type: :linear, label: { layout: { x_mode: :edge, y_mode: :edge, x: 0.07, y: 0.2 } } }] },
            { values: "S!$B$1:$B$3", secondary_axis: true }
          ],
          data_labels: { show_value: true, labels: [{ index: 1, show_value: true, layout: { x_mode: :edge, y_mode: :edge, x: 0.08, y: 0.2 } }] }
        )
      end
    end)
    chart_xml = ->(file) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file)) { |zip| zip.read_entry("xl/charts/chart1.xml") } }
    written = chart_xml.call(bytes)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    assert_equal([0.01, 0.02, 0.03, 0.04, 0.05, 0.06, 0.07, 0.08], written.scan(/<c:x val="([^"]+)"/).flatten.map(&:to_f).uniq.sort)
    assert_equal(9, written.scan('<c:xMode val="edge"/><c:yMode val="edge"/><c:x ').size)
    assert_equal(written, chart_xml.call(Xlsxrb.write(loaded)))
    options = loaded.sheet("S").charts.first.to_h
    places = { title_layout: 0.01, plot_area_layout: 0.03, cat_axis_title_layout: 0.04, val_axis_title_layout: 0.05, sec_val_axis_title_layout: 0.06 }
    assert_equal(places.transform_values { |x| { x_mode: :edge, y_mode: :edge, x: x, y: 0.2, w: 0.5, h: 0.4 } }, options.slice(*places.keys))
  end

  test "a chart keeps the modes of the layout of a title, and a display-unit label does not move the plot area" do
    layout = '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.2"/></c:manualLayout></c:layout>'
    xml = <<~XML
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart><c:title>#{layout}</c:title><c:plotArea><c:layout/><c:barChart/>
          <c:valAx><c:axId val="2"/><c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl>#{layout}</c:dispUnitsLbl></c:dispUnits></c:valAx>
        </c:plotArea></c:chart>
      </c:chartSpace>
    XML
    listener = Xlsxrb::Ooxml::Reader::ChartTypeListener.new
    parser = Xlsxrb::Ooxml::XmlParser.sax2_parser(xml)
    parser.listen(listener)
    parser.parse
    assert_nil(listener.plot_area_layout)
    assert_equal({ x_mode: "edge", y_mode: "edge", x: 0.1, y: 0.2 }, listener.title_layout)
    chart = Xlsxrb::Elements::Chart.new(type: :bar, title: "T", title_layout: listener.title_layout, series: [{ values: "S!$A$1:$A$3" }])
    assert_include(Xlsxrb::Ooxml::Writer.new.send(:generate_chart_xml, chart.to_h), layout)
  end

  test "a loaded combination chart keeps the grouping of each of its groups" do
    values = { values: "S!$A$1:$A$3" }
    build = lambda do |**options|
      Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| 3.times { |i| s.row([i]) } && s.chart(:combo, **options) } })
    end
    chart_xml = ->(file) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file)) { |zip| zip.read_entry("xl/charts/chart1.xml") } }
    groupings = ->(file) { chart_xml.call(file).scan(%r{<c:(\w+Chart)>|<c:grouping val="(\w+)"/>}).flatten.compact }

    clustered = build.call(series: [{ **values, type: :bar }, { **values, type: :line }])
    assert_equal(%w[barChart clustered lineChart standard], groupings.call(clustered))
    loaded = Xlsxrb.load(StringIO.new(clustered))
    chart = loaded.sheet("S").charts.first
    assert_equal([:clustered, nil, :standard], [chart.grouping, *chart.series.map { |series| series[:grouping] }])
    assert_equal(chart_xml.call(clustered), chart_xml.call(Xlsxrb.write(loaded)))

    # Excel writes stacked columns under a line that is not stacked, on the same axes.
    stacked = build.call(grouping: :stacked, series: [{ **values, type: :bar }, { **values, type: :line }, { **values, type: :area }, { **values, type: :scatter }])
    edited = StringIO.new("".b)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(stacked)) do |zip|
      Xlsxrb::Ooxml::ZipWriter.open(edited) do |out|
        zip.entry_names.each do |name|
          part = zip.read_entry(name)
          part = part.sub('<c:lineChart><c:grouping val="stacked"/>', '<c:lineChart><c:grouping val="standard"/>').sub('<c:areaChart><c:grouping val="stacked"/>', "<c:areaChart>") if name == "xl/charts/chart1.xml"
          out.add_binary_entry(name, part.b)
        end
      end
    end
    loaded = Xlsxrb.load(StringIO.new(edited.string))
    chart = loaded.sheet("S").charts.first
    assert_equal([:stacked, nil, :standard, :standard, nil], [chart.grouping, *chart.series.map { |series| series[:grouping] }])
    assert_equal(%w[barChart stacked lineChart standard areaChart standard scatterChart], groupings.call(Xlsxrb.write(loaded)))
    assert_empty(capture_output { build.call(**chart.to_h.slice(:grouping), series: chart.series.map { |series| series.slice(:values, :type, :grouping) }) }.last)
  end

  test "a loaded chart keeps its pivot formats, plain up-down bars, and the box of its data labels" do
    pivot_formats = [
      { index: 0, fill: { color: "FF0000" }, line: { color: "00FF00", width: 2, dash: :dash }, marker: { symbol: :circle, size: 9 } },
      { index: 1, fill: { none: true } }
    ]
    values = { values: "S!$A$1:$A$3" }
    chart_xml = ->(file) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(file)) { |zip| zip.read_entry("xl/charts/chart1.xml") } }
    load_chart = lambda do |options|
      bytes = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| 3.times { |i| s.row([i]) } && s.chart(:line, **options) } })
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(chart_xml.call(bytes), chart_xml.call(Xlsxrb.write(loaded)))
      loaded.sheet("S").charts.first.to_h
    end
    chart = load_chart.call(series: [values], pivot_formats: pivot_formats, up_down_bars: true)
    marker = { symbol: :circle, size: 9 }
    assert_equal([{ idx: 0, fill_color: "FF0000", line_color: "00FF00", line_width: 2.0, line_dash: :dash, marker: marker }, { idx: 1, no_fill: true }],
                 chart[:pivot_fmts].map { |format| format.merge(format.slice(:line_dash).transform_values(&:to_sym)) })
    assert_equal(true, chart[:up_down_bars])
    [{ fill: { none: true } }, { line: { dash: :dash } }].each do |box|
      load_chart.call(series: [{ **values, data_labels: { show_value: true, **box } }])
      load_chart.call(series: [values, values], data_labels: { show_value: true, **box })
    end
  end

  test "a data label whose line has no fill keeps the fill of its box" do
    xml = <<~XML
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:dLbls><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dLbls></c:ser></c:barChart></c:plotArea></c:chart>
      </c:chartSpace>
    XML
    listener = Xlsxrb::Ooxml::Reader::ChartTypeListener.new
    parser = Xlsxrb::Ooxml::XmlParser.sax2_parser(xml)
    parser.listen(listener)
    parser.parse
    assert_equal([{ fill_color: "FF0000", no_line: true }] * 2, [listener.series.first[:data_labels], listener.data_labels])
  end

  test "load and read find the settings of a worksheet whose elements have a namespace prefix" do
    png = ["89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000a49444154789c6300010000050001"].pack("H*")
    bytes = Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row(%w[a b c])
        s.row([1, 2, 3])
        s.column(0, width: 20)
        s.merge("E1:F2")
        s.data_validation("B2:B4", type: :list, formula1: '"a,b"')
        s.conditional_format("A2:A4", type: :expression, formula: "A2>1")
        s.auto_filter = "A1:C2"
        s.sort_state("A2:C2", conditions: [{ ref: "A2:A2" }])
        s.freeze_pane(row: 1)
        s.sheet_protection = { sheet: true }
        s.sheet_properties = { tab_color: "FF0000" }
        s.sheet_calc_properties = { full_calculation_on_load: true }
        s.sheet_format = { default_row_height: 20 }
        s.page_setup = { orientation: :landscape }
        s.page_margins = { left: 1 }
        s.header_footer = { odd_header: "&CX" }
        s.print_options = { grid_lines: true }
        s.row_break(2)
        s.column_break(2)
        s.protected_range("R", "A1:B2")
        s.cell_watch("A1")
        s.ignored_error("A1:A2", number_stored_as_text: true)
        s.phonetic_properties = { font_id: 0, type: :hiragana }
        s.background_image = png
      end
    end)
    prefixed = StringIO.new("".b)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) do |zip|
      Xlsxrb::Ooxml::ZipWriter.open(prefixed) do |out|
        zip.entry_names.each do |name|
          part = zip.read_entry(name)
          part = part.gsub(%r{<(/?)([A-Za-z]\w*)(?=[\s>/])}, '<\1x:\2').sub('xmlns="', 'xmlns:x="') if name == "xl/worksheets/sheet1.xml"
          out.add_binary_entry(name, part.b)
        end
      end
    end
    readers = %i[
      columns merged_cells data_validations conditional_formats auto_filter sort_state freeze_pane sheet_protection sheet_properties
      sheet_calculation_properties sheet_format page_setup page_margins header_footer print_options row_breaks column_breaks
      protected_ranges cell_watches ignored_errors phonetic_properties background_image
    ]
    settings = ->(sheet) { readers.to_h { |reader| [reader, sheet.public_send(reader)] } }
    want = settings.call(Xlsxrb.load(StringIO.new(bytes)).sheet("S"))
    assert_empty(want.select { |_, value| value.nil? || (value.respond_to?(:empty?) && value.empty?) }.keys)
    assert_equal(want, settings.call(Xlsxrb.load(StringIO.new(prefixed.string)).sheet("S")))
    Xlsxrb.read(StringIO.new(prefixed.string)) { |sheet| assert_equal(want, settings.call(sheet)) }
  end

  test "every value of header_footer is written, in build and stream, and kept when a loaded workbook is written" do
    settings = {
      odd_header: "&COdd", odd_footer: "&CFoot", even_header: "&CEven", even_footer: "&CEven foot", first_header: "&CFirst <1>", first_footer: "&CFirst foot",
      different_odd_even: true, different_first: true, scale_with_document: false, align_with_margins: false
    }
    held = settings.transform_keys(scale_with_document: :scale_with_doc) # to_h keeps the old name until 0.4.0
    populate = lambda do |w|
      w.sheet("S") do |s|
        s.row(["a"])
        s.header_footer = settings
      end
      w.sheet("Default") { |s| s.header_footer = { odd_header: "&CX", different_odd_even: false, different_first: false, scale_with_document: true, align_with_margins: true } }
    end
    built = Xlsxrb.write(Xlsxrb.build(&populate))
    [built, Xlsxrb.write(&populate), Xlsxrb.write(Xlsxrb.load(StringIO.new(built)))].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))
      assert_equal([held, { odd_header: "&CX" }], Xlsxrb.load(StringIO.new(bytes)).sheets.map { |sheet| sheet.header_footer.to_h })
      streamed = []
      Xlsxrb.read(StringIO.new(bytes)) { |sheet| streamed << sheet.header_footer.to_h }
      assert_equal([held, { odd_header: "&CX" }], streamed)
    end
    entry = ->(name) { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(built)) { |zip| zip.read_entry(name) } }
    xml = entry.call("xl/worksheets/sheet1.xml")
    assert_include(xml, '<headerFooter differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="0"><oddHeader>')
    assert_include(xml, "<firstHeader>&amp;CFirst &lt;1&gt;</firstHeader><firstFooter>&amp;CFirst foot</firstFooter></headerFooter>")
    assert_include(entry.call("xl/worksheets/sheet2.xml"), "<headerFooter><oddHeader>")
  end

  test "WorkbookBuilder#core_properties configures correctly" do
    wb = Xlsxrb.build do |w|
      w.core_properties(creator: "test")
      w.sheet("S")
    end
    assert_equal({ creator: "test" }, wb.core_properties.to_h)
    assert_equal({}, wb.unmapped_data)
  end

  test "WorkbookBuilder#app_properties configures correctly" do
    wb = Xlsxrb.build do |w|
      w.app_properties(company: "test")
      w.sheet("S")
    end
    assert_equal({ company: "test" }, wb.app_properties.to_h)
  end

  test "WorkbookBuilder#custom_property configures correctly" do
    wb = Xlsxrb.build do |w|
      w.custom_property("test", "test")
      w.sheet("S")
    end
    assert_equal("test", wb.custom_properties["test"].value)
    assert_equal(:string, wb.custom_properties["test"].type)
  end

  test "WorkbookBuilder#workbook_protection configures correctly" do
    wb = Xlsxrb.build do |w|
      w.workbook_protection(password: "123")
      w.sheet("S")
    end
    # A plain-text password is stored as a SHA-512 hash, never as given.
    protection = wb.workbook_protection
    assert_equal(["SHA-512", 100_000], [protection.algorithm_name, protection.spin_count])
    assert_not_include(protection.to_h, :password)
  end

  test "Elements::Workbook provides document properties and protection accessors" do
    wb = Xlsxrb.build do |w|
      w.core_properties(title: "Quarterly Report", creator: "Finance Team")
      w.app_properties(company: "Acme Corp")
      w.custom_property("Confidential", true, type: :boolean)
      w.workbook_protection(lock_structure: true)
      w.sheet("S") do |s|
        s.row(["data"])
      end
    end

    assert_equal("Quarterly Report", wb.core_properties.title)
    assert_equal("Finance Team", wb.core_properties.creator)
    assert_equal("Acme Corp", wb.app_properties.company)
    assert_equal(true, wb.custom_properties["Confidential"].value)
    assert_true(wb.workbook_protection.lock_structure?)

    # Test round-trip via write and read
    binary = Xlsxrb.write(wb)
    read_wb = Xlsxrb.load(StringIO.new(binary))

    assert_equal("Quarterly Report", read_wb.core_properties.title)
    assert_equal("Finance Team", read_wb.core_properties.creator)
    assert_equal("Acme Corp", read_wb.app_properties.company)
    assert_equal(1, read_wb.custom_properties.size)
    assert_equal("Confidential", read_wb.custom_properties["Confidential"].name)
    assert_equal(true, read_wb.custom_properties["Confidential"].value)
    assert_true(read_wb.workbook_protection.lock_structure?)
  end

  test "WorksheetBuilder#split_pane configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.split_pane(x_split: 1, y_split: 1)
      end
    end
    val = wb.sheet(0).split_pane
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#page_margins configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.page_margins(left: 0.5)
      end
    end
    val = wb.sheet(0).page_margins
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#page_setup configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.page_setup(orientation: :landscape)
      end
    end
    val = wb.sheet(0).page_setup
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#sheet_protection configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sheet_protection(password: "123")
      end
    end
    val = wb.sheet(0).sheet_protection
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#filter_column configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.filter_column(0, { type: :filters, values: %w[A B] })
      end
    end
    assert_equal(%w[A B], wb.sheet(0).filter_columns[0].filters)
    assert_raise_message("unknown filter type: :value (expected one of :filters, :custom, :dynamic, :top10, :color_filter, :icon_filter)") do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.filter_column(0, { type: :value }) } }
    end
  end

  test "WorksheetBuilder#sort_state configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sort_state("A1:A10", [])
      end
    end
    val = wb.sheet(0).sort_state
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#data_validation configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.data_validation("A1", type: :whole)
      end
    end
    val = wb.sheet(0).data_validations
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#conditional_format configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.conditional_format("A1", type: :cell_is)
      end
    end
    val = wb.sheet(0).conditional_formats
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#table configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s << %w[A B] << [1, 2]
        s.table("A1:B2", columns: [{ name: "A" }, { name: "B" }])
      end
    end
    val = wb.sheet(0).tables
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#comment configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.comment("A1", "test")
      end
    end
    val = wb.sheet(0).comments
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#image configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.image(KitchenSinkWorkbook::MINIMAL_PNG, from_column: 0, from_row: 0)
      end
    end
    val = wb.sheet(0).images
    assert_not_nil(val)
    assert_equal(1, val.size)
    assert_equal("image1.png", val.first.filename)
    assert_equal("image/png", val.first.content_type)
  end

  test "WorksheetBuilder#shape configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.shape(preset: :rect, from_column: 0, from_row: 0)
      end
    end
    val = wb.sheet(0).shapes
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorkbookBuilder#defined_name configures correctly" do
    wb = Xlsxrb.build do |w|
      w.defined_name("A", "B")
      w.sheet("S")
    end
    val = wb.defined_names
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#print_area configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.print_area = "A1:A2" }
    end
    val = wb.defined_names
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#print_titles configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.print_titles(rows: "1:2") }
    end
    val = wb.defined_names
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#print_options configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.print_options(headings: true)
      end
    end
    val = wb.sheet(0).print_options
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#sheet_properties configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sheet_properties(tab_color: "FF0000")
      end
    end
    val = wb.sheet(0).sheet_properties
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#sheet_view configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sheet_view(zoom_scale: 150)
      end
    end
    val = wb.sheet(0).sheet_view
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  test "WorksheetBuilder#hyperlink and StreamWriter#hyperlink accept Elements::Hyperlink" do
    hl = Xlsxrb.hyperlink("https://example.com", display: "Example Site", tooltip: "Go to Example")

    # StreamWriter
    stream_data = Xlsxrb.write do |w|
      w.sheet("Links") do |s|
        s.row(["Test"])
        s.hyperlink("A1", hl)
      end
    end
    xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(stream_data)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_includes(xml, 'tooltip="Go to Example"')
    assert_includes(xml, 'display="Example Site"')

    # WorksheetBuilder
    wb = Xlsxrb.build do |w|
      w.sheet("Links") do |s|
        s.row(["Test"])
        s.hyperlink("A1", hl)
      end
    end
    dom_data = Xlsxrb.write(wb)
    dom_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(dom_data)) { |zr| zr.read_entry("xl/worksheets/sheet1.xml") }
    assert_includes(dom_xml, 'tooltip="Go to Example"')
    assert_includes(dom_xml, 'display="Example Site"')
  end

  test "WorksheetBuilder#sparkline_group configures correctly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.sparkline_group(sparklines: ["A1"])
      end
    end
    val = wb.sheet(0).sparkline_groups
    assert_not_nil(val)
    assert_not_equal([], val)
    assert_not_equal({}, val)
  end

  # Tests migrated from test/facade_detailed_mutation_test.rb
  test "ChartBuilder#series adds value directly when no block given" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(:column) do |c|
          c.series(values: "Sheet1!$B$1:$B$5")
        end
      end
    end
    c = wb.sheet(0).charts.first
    assert_equal [{ values: "Sheet1!$B$1:$B$5" }], c.series
  end

  test "WorksheetBuilder#hyperlink captures options properly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.hyperlink("A1", "https://example.com", tooltip: "Example")
      end
    end
    links = wb.sheet(0).hyperlinks
    assert_equal "Example", links["A1"].tooltip
  end

  test "WorksheetBuilder#pivot_table captures options properly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.pivot_table("Sheet1!A1:B10", field_names: %w[A B], row_fields: ["A"], data_fields: ["B"], name: "Pivot1")
      end
    end
    pivots = wb.sheet(0).pivot_tables
    assert_equal "Pivot1", pivots.first.name
  end

  test "WorksheetBuilder#merge supports different forms" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.merge("A1:B2")
      end
    end
    merges = wb.sheet(0).merged_cells
    assert_equal "A1:B2", merges.first
  end

  test "WorksheetBuilder#selection captures active cell" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.selection("C3")
      end
    end
    sel = wb.sheet(0).selections.first
    assert_equal "C3", sel.active_cell
  end

  test "WorksheetBuilder#row_break adds row breaks" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row_break(10)
        s.row_break(20)
      end
    end
    breaks = wb.sheet(0).row_breaks
    assert_equal 10, breaks[0].id
    assert_equal 20, breaks[1].id
  end

  test "WorksheetBuilder#column_break adds col breaks" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.column_break("C")
        s.column_break(5)
      end
    end
    breaks = wb.sheet(0).column_breaks
    assert_equal 2, breaks[0].id
    assert_equal 5, breaks[1].id
  end

  test "WorksheetBuilder#auto_filter captures range" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.auto_filter = "A1:B10"
      end
    end
    filter = wb.sheet(0).auto_filter
    assert_equal "A1:B10", filter
  end

  test "WorksheetBuilder#filter_column captures options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.filter_column(0, { type: :custom, operator: "equal", val: "A" })
      end
    end
    assert_equal([{ operator: "equal", val: "A" }], wb.sheet(0).filter_columns[0].custom_filters)
    assert_raise_message(/\Aunknown keyword: :val for Xlsxrb::Elements::FilterColumn/) do
      Xlsxrb.build { |w| w.sheet("S1") { |s| s.filter_column(0, { val: "A" }) } }
    end
  end

  test "WorksheetBuilder#sort_state captures ref" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.sort_state("A2:A10", [])
      end
    end
    state = wb.sheet(0).sort_state
    assert_equal "A2:A10", state.ref
  end

  test "WorksheetBuilder#data_validation captures validation" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.data_validation("A1", type: :list)
      end
    end
    vals = wb.sheet(0).data_validations
    assert_equal :list, vals.first.type
  end

  test "WorksheetBuilder#comment captures text" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.comment("A1", "Comment text", author: "Author")
      end
    end
    vals = wb.sheet(0).comments
    assert_equal "Comment text", vals.first.text
    assert_equal "Author", vals.first.author
  end

  test "WorksheetBuilder#sparkline_group captures options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.sparkline_group(sparklines: ["A1"])
      end
    end
    vals = wb.sheet(0).sparkline_groups
    assert_equal 1, vals.first.sparklines.size
  end

  test "WorksheetBuilder#freeze_pane captures cell" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.freeze_pane(row: 1, column: "B")
      end
    end
    pane = wb.sheet(0).freeze_pane
    assert_equal 1, pane.row
    assert_equal 1, pane.column
  end

  test "WorksheetBuilder#split_pane captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.split_pane(x_split: 10, y_split: 20)
      end
    end
    pane = wb.sheet(0).split_pane
    assert_equal 10, pane.x_split
    assert_equal 20, pane.y_split
  end

  test "WorksheetBuilder#page_margins captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.page_margins(left: 1.0)
      end
    end
    marg = wb.sheet(0).page_margins
    assert_equal 1.0, marg.left
  end

  # Tests migrated from test/facade_detailed_mutation_test_3.rb
  test "WorksheetBuilder#shape captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.shape(preset: :rect, text: "Hi")
      end
    end
    shapes = wb.sheet(0).shapes
    assert_equal :rect, shapes.first.preset
    assert_equal "Hi", shapes.first.text
    assert_equal 1, shapes.size
  end

  test "WorksheetBuilder#table captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s << %w[A B] << [1, 2]
        s.table("A1:B10", columns: %w[A B], name: "Table1")
      end
    end
    tables = wb.sheet(0).tables
    assert_equal "Table1", tables.first.name
    assert_equal({}, wb.sheet(0).unmapped_data)
  end

  test "WorkbookBuilder#custom_property captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S")
      w.custom_property("Prop1", "Val1")
    end
    assert_equal "Val1", wb.custom_properties["Prop1"].value
  end

  test "WorksheetBuilder#print_area captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("Sheet1") { |s| s.print_area = "A1:B10" }
    end
    assert(wb.defined_names.any? { |d| d.name == "_xlnm.Print_Area" })
  end

  test "WorkbookBuilder#core_properties captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S")
      w.core_properties(creator: "Dev")
    end
    assert_equal "Dev", wb.core_properties.creator
  end

  # Tests migrated from test/facade_detailed_mutation_test_4.rb
  test "WorksheetBuilder#row captures height" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row([1, 2], height: 30)
      end
    end
    row = wb.sheet(0).rows.first
    assert_equal 30, row.height
    assert_equal 1, row.cells[0].value
  end

  test "WorksheetBuilder#column captures options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.column(0, width: 25, hidden: true)
      end
    end
    col = wb.sheet(0).columns.first
    assert_equal 25, col.width
    assert_equal true, col.hidden?
  end

  test "WorkbookBuilder#workbook_properties captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1")
      w.workbook_properties(date1904: true)
    end
    assert_equal true, wb.workbook_properties.date1904?
  end

  test "WorksheetBuilder#page_setup captures options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.page_setup(paper_size: 9, orientation: :landscape)
      end
    end
    setup = wb.sheet(0).page_setup
    assert_equal 9, setup.paper_size
    assert_equal :landscape, setup.orientation
  end

  test "WorksheetBuilder#conditional_format captures values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.conditional_format("A1:A10", type: :cell_is, operator: :greater_than, formulas: "10")
      end
    end
    cf = wb.sheet(0).conditional_formats
    assert_equal "A1:A10", cf.first.sqref
    assert_equal :cell_is, cf.first.type
    assert_equal :greater_than, cf.first.operator
    assert_equal ["10"], cf.first.formulas
  end

  test "ChartBuilder#title works via method_missing" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(type: :pie) do |c|
          c.title text: "My Chart"
        end
      end
    end
    chart = wb.sheet(0).charts.first
    assert_equal({ text: "My Chart" }, chart.title)
  end

  test "ChartBuilder#legend works via method_missing" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(type: :pie) do |c|
          c.legend position: :bottom
        end
      end
    end
    chart = wb.sheet(0).charts.first
    assert_equal(Xlsxrb::Elements::ChartLegend.new(position: :bottom), chart.legend)
  end

  test "ChartBuilder#category_axis works via method_missing" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(type: :pie) do |c|
          c.category_axis title: "X Axis"
        end
      end
    end
    chart = wb.sheet(0).charts.first
    assert_equal({ title: "X Axis" }, chart.category_axis)
  end

  test "ChartBuilder#value_axis works via method_missing" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(type: :pie) do |c|
          c.value_axis title: "Y Axis"
        end
      end
    end
    chart = wb.sheet(0).charts.first
    assert_equal({ title: "Y Axis" }, chart.value_axis)
  end

  test "WorksheetBuilder#chart without block" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.chart(type: :column, title: { text: "No Block" })
      end
    end
    chart = wb.sheet(0).charts.first
    assert_equal({ text: "No Block" }, chart.title)
  end

  test "Xlsxrb.write writes string directly" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row [1]
      end
    end
    out = StringIO.new
    Xlsxrb.write(out, wb)
    assert out.string.start_with?("PK")
  end

  test "Xlsxrb.write streaming output yields chunks" do
    out = StringIO.new
    Xlsxrb.write(out) do |w|
      w.sheet("S") do |s|
        s.row [1]
      end
    end
    assert out.string.start_with?("PK")
  end

  test "WorksheetBuilder#row with formula" do
    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row [Xlsxrb.formula("SUM(A1:A2)")]
      end
    end
    cell = wb.sheet(0).rows.first.cells.first
    assert_equal "SUM(A1:A2)", cell.formula.expression
  end

  # Tests migrated from test/facade_detailed_mutation_test_5.rb
  test "Xlsxrb.rich_text creates RichText object" do
    rt = Xlsxrb.rich_text("bold part", bold: true)
    assert_equal "Xlsxrb::Elements::RichText", rt.class.name
    assert_equal 1, rt.runs.size
    assert_true(rt.runs[0].font.bold?)
  end

  test "WorkbookBuilder#sheet captures multiple sheets" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1")
      w.sheet("S2")
      w.sheet("S3")
    end
    assert_equal 3, wb.sheets.size
    assert_equal %w[S1 S2 S3], wb.sheets.map(&:name)
  end

  test "WorksheetBuilder#column custom_width and outline_level" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.column(0..2, width: 25, outline_level: 2, custom_width: true)
      end
    end
    col = wb.sheet(0).columns.first
    assert_equal 25, col.width
    assert_equal 2, col.outline_level
    assert_equal true, col.custom_width?
  end

  test "Xlsxrb.read parses workbook" do
    temp = Tempfile.new(["test_read", ".xlsx"])
    Xlsxrb.write(temp.path) do |w|
      w.sheet("S1") { |s| s.row ["A"] }
    end

    wb = Xlsxrb.load(temp.path)
    assert_equal "S1", wb.sheets.first.name
    assert_equal "A", wb.sheets.first.rows.first.cells.first.value
  ensure
    temp&.close
    temp&.unlink
  end

  test "WorksheetBuilder#merge with options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.merge("A1:B2")
      end
    end
    merges = wb.sheet(0).merged_cells
    assert_equal "A1:B2", merges.first
  end

  test "WorksheetBuilder#row_break creates break" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row_break(5)
      end
    end
    breaks = wb.sheet(0).row_breaks
    assert breaks
  end

  test "WorksheetBuilder#column_break creates break" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.column_break("C")
      end
    end
    breaks = wb.sheet(0).column_breaks
    assert breaks
  end

  test "WorksheetBuilder#selection captures active cell coordinate" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.selection("D4")
      end
    end
    selection = wb.sheet(0).selections.first
    assert_equal "D4", selection.active_cell
  end

  test "WorksheetBuilder#data_validation captures options" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.data_validation("A1:A10", type: :list)
      end
    end
    val = wb.sheet(0).data_validations.first
    assert_equal :list, val.type
  end

  test "Elements::Cell#to_i converts string" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "123")
    assert_equal 123, cell.to_i
  end

  test "Elements::Cell#to_f converts string" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "123.45")
    assert_equal 123.45, cell.to_f
  end

  test "Elements::Cell#to_s returns string value" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 123)
    assert_equal "123", cell.to_s
  end

  test "Elements::Cell#to_date converts datetime" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 46_204.5)
    date = cell.to_date
    assert_not_nil date
    assert_equal 2026, date.year
  end

  test "Elements::Cell#to_time converts datetime" do
    cell = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 46_204.5)
    time = cell.to_time
    assert_not_nil time
    assert_equal 2026, time.year
  end

  test "Elements::Row#cell_at works" do
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A"),
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B")
                                    ])
    assert_equal "A", row.cell_at(0).value
    assert_equal "B", row.cell_at(1).value
  end

  test "Elements::Row#each_cell iterates" do
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A"),
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B")
                                    ])
    cells = []
    row.each_cell { |c| cells << c.value }
    assert_equal %w[A B], cells
  end

  test "Elements::Row#values returns array" do
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A"),
                                      Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B")
                                    ])
    assert_equal %w[A B], row.values
  end

  test "Elements::Row#to_a returns cells via Enumerable#to_a" do
    c1 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "B")
    row = Xlsxrb::Elements::Row.new(index: 0, cells: [c1, c2])
    assert_equal [c1, c2], row.to_a
    assert_equal %w[A B], row.values
  end

  test "Elements::Worksheet#cell_value works" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
                                                                     ])
                                         ])
    assert_equal "A", ws["A1"]&.value
  end

  test "Elements::Worksheet#cells returns flattened array" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
                                                                     ]),
                                           Xlsxrb::Elements::Row.new(index: 1, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "B")
                                                                     ])
                                         ])
    assert_equal %w[A B], ws.cells.map(&:value)
  end

  test "Elements::Worksheet#first_row works" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
                                                                     ]),
                                           Xlsxrb::Elements::Row.new(index: 1, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "B")
                                                                     ])
                                         ])
    assert_equal "A", ws.first_row.cells[0].value
  end

  test "Elements::Worksheet#last_row works" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
                                                                     ]),
                                           Xlsxrb::Elements::Row.new(index: 1, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 1, column_index: 0, value: "B")
                                                                     ])
                                         ])
    assert_equal "B", ws.last_row.cells[0].value
  end

  test "Elements::Worksheet#row_at works" do
    ws = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [
                                           Xlsxrb::Elements::Row.new(index: 0, cells: [
                                                                       Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "A")
                                                                     ])
                                         ])
    assert_equal "A", ws.row_at(0).cells[0].value
  end

  test "Elements::Workbook#sheet_names works" do
    wb = Xlsxrb::Elements::Workbook.new(sheets: [
                                          Xlsxrb::Elements::Worksheet.new(name: "S1", rows: []),
                                          Xlsxrb::Elements::Worksheet.new(name: "S2", rows: [])
                                        ])
    assert_equal %w[S1 S2], wb.sheet_names
  end

  test "Elements::Cell.validate validates correctly" do
    assert_equal [], Xlsxrb::Elements::Cell.validate(0, 0, "A")
    assert_not_equal [], Xlsxrb::Elements::Cell.validate(-1, 0, "A")
  end

  test "Elements::Column.validate validates correctly" do
    assert_equal [], Xlsxrb::Elements::Column.validate(0)
    assert_not_equal [], Xlsxrb::Elements::Column.validate(-1)
  end

  test "Elements::Row.validate validates correctly" do
    assert_equal [], Xlsxrb::Elements::Row.validate(0, [])
    assert_not_equal [], Xlsxrb::Elements::Row.validate(-1, [])
  end

  test "Elements::Workbook.validate validates correctly" do
    assert_equal [], Xlsxrb::Elements::Workbook.validate([Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [])])
  end

  test "Elements::Worksheet.validate validates correctly" do
    assert_equal [], Xlsxrb::Elements::Worksheet.validate("Sheet1", [])
    assert_not_equal [], Xlsxrb::Elements::Worksheet.validate("", [])
  end

  test "Elements::Workbook#sheet finds sheet" do
    s1 = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [])
    s2 = Xlsxrb::Elements::Worksheet.new(name: "S2", rows: [])
    wb = Xlsxrb::Elements::Workbook.new(sheets: [s1, s2], workbook_view: { active_sheet_index: 1, first_sheet_index: 1 })
    assert_equal s1, wb.sheet("S1")
    assert_equal s1, wb.sheet(0)
    assert_nil wb.sheet("S3")
    assert_equal 1, wb.active_sheet_index
    assert_equal s2, wb.active_sheet
    assert_equal 1, wb.first_sheet_index
    assert_equal s2, wb.first_sheet
  end

  test "Elements::Workbook#each yields sheets" do
    s1 = Xlsxrb::Elements::Worksheet.new(name: "S1", rows: [])
    wb = Xlsxrb::Elements::Workbook.new(sheets: [s1])
    yielded = wb.map { |s| s }
    assert_equal [s1], yielded
  end

  test "StyleBuilder#font method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.font(name: "Arial", size: 12)
    assert_equal "Arial", builder.font_props[:name]
    assert_equal 12, builder.font_props[:size]
  end

  test "StyleBuilder#bold= and bold? methods" do
    builder = Xlsxrb::StyleBuilder.new
    builder.bold = true
    assert_equal true, builder.bold?
    assert_equal true, builder.font_props[:bold]
  end

  test "StyleBuilder#italic= and italic? methods" do
    builder = Xlsxrb::StyleBuilder.new
    builder.italic = true
    assert_equal true, builder.italic?
    assert_equal true, builder.font_props[:italic]
  end

  test "StyleBuilder#font_size= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.font_size = 16
    assert_equal 16, builder.font_size
    assert_equal 16, builder.font_props[:size]
  end

  test "StyleBuilder#font_name= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.font_name = "Times"
    assert_equal "Times", builder.font_name
    assert_equal "Times", builder.font_props[:name]
  end

  test "StyleBuilder#font_color= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.font_color = "FF00FF"
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF00FF"), builder.font_color
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF00FF"), builder.font_props[:color]
  end

  test "StyleBuilder#underline= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.underline = :double
    assert_equal :double, builder.underline
    assert_equal :double, builder.font_props[:underline]
  end

  test "StyleBuilder#strike= and strike? methods" do
    builder = Xlsxrb::StyleBuilder.new
    builder.strike = true
    assert_equal true, builder.strike?
    assert_equal true, builder.font_props[:strike]
  end

  test "StyleBuilder#font_vertical_align= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.font_vertical_align = :superscript
    assert_equal :superscript, builder.font_vertical_align
    assert_equal :superscript, builder.font_props[:vert_align]
  end

  test "StyleBuilder#fill_pattern method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.fill_pattern(:solid, foreground_color: "112233")
    assert_equal :solid, builder.fill_props[:pattern_type]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF112233"), builder.fill_props[:fg_color]
  end

  test "StyleBuilder#fill_color= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.fill_color = "00FF00"
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), builder.fill_color
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), builder.fill_props[:fg_color]
    assert_equal :solid, builder.fill_props[:pattern_type]
  end

  test "StyleBuilder#fill method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.fill(pattern_type: :dark_gray, background_color: "FFFFFF")
    assert_equal :dark_gray, builder.fill_props[:pattern_type]
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFFFFFF"), builder.fill_props[:bg_color]

    err = assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.style(:bad, fill: { pattern: :solid, foreground_color: "FF0000" }) }
    end
    assert_include(err.message, ":pattern_type")
    assert_equal(
      :solid,
      Xlsxrb.build do |w|
        w.style(:ok, fill: { pattern_type: :solid, foreground_color: "FF0000" })
        w.sheet("S") { |s| s.row([1]) }
      end.styles.fills.last.pattern_type
    )
  end

  test "StyleBuilder#fill_gradient method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.fill_gradient(type: :linear, degree: 45)
    assert_equal :linear, builder.fill_props[:gradient][:type]
    assert_equal 45, builder.fill_props[:gradient][:degree]
  end

  test "StyleBuilder#border method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border(left: { style: :thick })
    assert_equal :thick, builder.border_props[:left][:style]
  end

  test "StyleBuilder#border_all= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_all = { style: :dashed }
    assert_equal :dashed, builder.border_props[:left][:style]
    assert_equal :dashed, builder.border_props[:right][:style]
    assert_equal :dashed, builder.border_props[:top][:style]
    assert_equal :dashed, builder.border_props[:bottom][:style]
  end

  test "StyleBuilder#border_left= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_left = { style: :dotted }
    assert_equal :dotted, builder.border_props[:left][:style]
  end

  test "StyleBuilder#border_right= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_right = { style: :dotted }
    assert_equal :dotted, builder.border_props[:right][:style]
  end

  test "StyleBuilder#border_top= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_top = { style: :dotted }
    assert_equal :dotted, builder.border_props[:top][:style]
  end

  test "StyleBuilder#border_bottom= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_bottom = { style: :dotted }
    assert_equal :dotted, builder.border_props[:bottom][:style]
  end

  test "StyleBuilder#border_diagonal= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.border_diagonal = { style: :thin, up: true }
    assert_equal :thin, builder.border_props[:diagonal][:style]
    assert_equal true, builder.border_props[:diagonal_up]
  end

  test "StyleBuilder#align_horizontal= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.align_horizontal = :center
    assert_equal :center, builder.align_horizontal
    assert_equal :center, builder.alignment.horizontal
  end

  test "StyleBuilder#align_vertical= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.align_vertical = :center
    assert_equal :center, builder.align_vertical
    assert_equal :center, builder.alignment.vertical
  end

  test "StyleBuilder#wrap_text= and wrap_text? methods" do
    builder = Xlsxrb::StyleBuilder.new
    builder.wrap_text = true
    assert_equal true, builder.wrap_text?
    assert_equal true, builder.alignment.wrap_text?
  end

  test "StyleBuilder#shrink_to_fit= and shrink_to_fit? methods" do
    builder = Xlsxrb::StyleBuilder.new
    builder.shrink_to_fit = true
    assert_equal true, builder.shrink_to_fit?
    assert_equal true, builder.alignment.shrink_to_fit?
  end

  test "StyleBuilder#text_rotation= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.text_rotation = 45
    assert_equal 45, builder.text_rotation
    assert_equal 45, builder.alignment.text_rotation
    # The file holds an angle below 0 as one above 90.
    { -1 => 91, -45 => 135, -90 => 180, 0 => 0, 90 => 90, 91 => 91, 180 => 180, 255 => 255, nil => nil }.each do |given, held|
      builder.text_rotation = given
      assert_equal(held, builder.text_rotation, given.inspect)
    end
    assert_raise(ArgumentError) { builder.text_rotation = -91 }
    definition = lambda do |w|
      w.style(:down, text_rotation: -45)
      w.style(:nested, alignment: { text_rotation: -60 })
      w.sheet("S") { |s| s.row(%w[a b], cell_styles: %i[down nested]) }
    end
    [Xlsxrb.write(Xlsxrb.build(&definition)), Xlsxrb.write(&definition)].each do |bytes|
      formats = Xlsxrb.load(StringIO.new(bytes)).styles.cell_formats
      assert_equal([135, 150], formats.filter_map { |format| format.alignment&.text_rotation })
    end
  end

  test "StyleBuilder#indent= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.indent = 2
    assert_equal 2, builder.indent
    assert_equal 2, builder.alignment.indent
  end

  test "StyleBuilder#number_format= method" do
    builder = Xlsxrb::StyleBuilder.new
    builder.number_format = 14
    assert_equal 14, builder.number_format
  end
  test "WorksheetBuilder#row handles Hash values" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row({ "B" => 1, "D" => 2 })
      end
    end
    cells = wb.sheet(0).rows[0].cells
    assert_equal 1, cells[0].value
    assert_equal 2, cells[1].value
  end
  test "WorksheetBuilder#row handles Hash styles with ranges" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.style("bold", font: { bold: true })
        s.style("italic", font: { italic: true })
        s.row([1, 2, 3, 4, 5], cell_styles: { "A" => "bold", "C".."D" => "italic" })
      end
    end
    cells = wb.sheet(0).rows[0].cells
    # Styles might be converted to indices, let's just assert they are non-nil integers
    assert_kind_of Integer, cells[0].style_index
    assert_nil cells[1].style_index
    assert_kind_of Integer, cells[2].style_index
    assert_kind_of Integer, cells[3].style_index
    assert_nil cells[4].style_index
  end
  test "WorksheetBuilder#row handles Time values and auto-formats" do
    t = Time.new(2026, 1, 1, 12, 0, 0)
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row([t])
      end
    end
    cells = wb.sheet(0).rows[0].cells
    assert_kind_of Integer, cells[0].style_index
  end
  test "WorksheetBuilder#row and StreamWriter#row reject Array cell values and require explicit RichText" do
    rt = Xlsxrb.rich_text({ text: "Hello", font: { bold: true } }, { text: " World" })
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        err = assert_raises(ArgumentError) do
          s.row([[{ text: "Hello", bold: true }, { text: " World" }]])
        end
        assert_includes err.message, "Xlsxrb.rich_text"
        s.row([rt])
      end
    end
    val = wb.sheet(0).rows[0].cells[0].value
    assert_kind_of Xlsxrb::Elements::RichText, val
    assert_equal "Hello", val.runs[0].text
    assert_true(val.runs[0].font.bold?)
    assert_equal " World", val.runs[1].text

    Xlsxrb.write do |w|
      w.style("styled", bold: true)
      w.sheet("S1") do |s|
        err_unstyled = assert_raises(ArgumentError) { s.row([[{ text: "Hello" }]]) }
        assert_includes err_unstyled.message, "Xlsxrb.rich_text"
        err_styled = assert_raises(ArgumentError) { s.row([[{ text: "Hello" }]], cell_styles: :styled) }
        assert_includes err_styled.message, "Xlsxrb.rich_text"
      end
    end
  end
  test "WorksheetBuilder#row handles inline Hash styles" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row([1], cell_styles: [{ font: { bold: true } }])
      end
    end
    cells = wb.sheet(0).rows[0].cells
    assert_kind_of Integer, cells[0].style_index
  end
  test "WorksheetBuilder#row and StreamWriter#row reject Hash cell values and require explicit Formula" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        err_formula_hash = assert_raises(ArgumentError) { s.row([{ formula: "SUM(A1:A2)", value: 3 }]) }
        assert_includes err_formula_hash.message, "Xlsxrb.formula"
        err_plain_hash = assert_raises(ArgumentError) { s.row([{ arbitrary: 1 }]) }
        assert_includes err_plain_hash.message, "Xlsxrb.formula"
        s.row([Xlsxrb.formula("SUM(A1:A2)", cached_value: 3)])
      end
    end
    cell = wb.sheet(0).rows[0].cells[0]
    assert_equal "SUM(A1:A2)", cell.formula.expression
    assert_equal 3, cell.value

    Xlsxrb.write do |w|
      w.style("styled", bold: true)
      w.sheet("S1") do |s|
        err_unstyled = assert_raises(ArgumentError) { s.row([{ formula: "SUM(A1:A2)", value: 3 }]) }
        assert_includes err_unstyled.message, "Xlsxrb.formula"
        err_plain = assert_raises(ArgumentError) { s.row([{ arbitrary: 1 }]) }
        assert_includes err_plain.message, "Xlsxrb.formula"
        err_styled = assert_raises(ArgumentError) { s.row([{ formula: "SUM(A1:A2)", value: 3 }], cell_styles: :styled) }
        assert_includes err_styled.message, "Xlsxrb.formula"
      end
    end
  end

  test "Writer handles all sheet configuration options" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.workbook_properties(update_links: :always)
      w.style("bold", font: { bold: true })

      w.sheet("Test") do |s|
        assert s.respond_to?(:row)

        s.freeze_pane(row: 1, column: 1)
        s.split_pane(x_split: 1000, y_split: 1000, top_left_cell: "B2")
        s.selection("A1", sqref: "A1:A2", pane: :top_right)
        s.sheet_view(show_grid_lines: false)
        s.row([1, 2, 3])

        s.merge("A1:C1")

        s.page_margins(left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2)
        s.print_options(grid_lines: true)
        s.page_setup(paper_size: 9, orientation: :landscape)
        s.header_footer(odd_header: "&L&T")

        s.sheet_protection(password: "secret", sheet: true)
      end
    end
    assert io.size.positive?
  end

  test "Writer raises error when writing to inactive sheet" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      s1 = nil
      w.sheet("S1") { |s| s1 = s }
      w.sheet("S2") { |s| s.row([1]) }
      assert_raise(Xlsxrb::Error) { s1.row([1]) }
    end
  end

  test "WorksheetBuilder#row raises error on invalid value type" do
    Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        assert_raise(ArgumentError) { s.row([Object.new]) }
      end
    end
  end

  test "WorksheetBuilder raises error for column width limit in strict mode" do
    Xlsxrb.build(strict_excel_mode: true) do |w|
      w.sheet("S1") do |s|
        assert_raise(ArgumentError) { s.column(0, width: 300) }
      end
    end
  end

  test "Additional Coverage for WorkbookBuilder and Date auto-format" do
    wb = Xlsxrb.build do |w|
      w.sheet("S1") do |s|
        s.row([Date.today])
        s.merge("A1:C1")
      end
    end
    assert wb
  end
  def test_workbook_builder_public_methods
    wb = Xlsxrb::WorkbookBuilder.new(strict_excel_mode: false)
    wb.workbook_properties(update_links: :always)

    # Check defined_name
    wb.defined_name("MyName", "Sheet1!$A$1", hidden: true)

    # Check properties
    wb.workbook_protection(password: "secret", lock_structure: true)
    wb.core_properties(title: "Test Title", creator: "Me")
    wb.app_properties(company: "MyCompany", manager: "Boss")
    wb.custom_property("MyCustomProp", "Value", type: :string)

    wb.sheet("Sheet1") do |sheet|
      sheet.print_area = "A1:D10"
      sheet.print_titles(rows: "1:2", columns: "A:B")
      sheet.row(["Data"])
    end

    workbook = wb.__send__(:finish)
    assert_instance_of Xlsxrb::Elements::Workbook, workbook
    assert_equal :always, workbook.workbook_properties.update_links
    assert_equal "Test Title", workbook.core_properties.title
    assert_equal "MyCompany", workbook.app_properties.company
    assert_equal "Me", workbook.core_properties.creator
    assert_equal "Boss", workbook.app_properties.manager
    assert_equal "MyCustomProp", workbook.custom_properties["MyCustomProp"].name
    assert_equal "SHA-512", workbook.workbook_protection.algorithm_name
    assert_equal({}, workbook.unmapped_data)
  end

  def test_worksheet_builder_public_methods
    wb = Xlsxrb::WorkbookBuilder.new(strict_excel_mode: false)
    wb.sheet("Sheet1") do |sheet|
      # sheet properties
      sheet.sheet_properties(tab_color: "FF0000")
      sheet.page_setup(orientation: :landscape)
      sheet.page_margins(left: 0.5)

      # rows
      sheet.row(%w[A1 B1 C1], height: 20)
      sheet.row([]) # empty row
      sheet.row([Xlsxrb.formula("SUM(1,2)"), Xlsxrb.rich_text(text: "Hi", bold: true)])

      # merges
      sheet.merge("A1:B1")

      # freeze panes
      sheet.freeze_pane(row: 1, column: 1)

      # column
      sheet.column(1, width: 15, hidden: false)

      # protection
      sheet.sheet_protection(password: "123")

      # data validation
      sheet.data_validation("A1", type: :list, formula1: '"A,B,C"')

      # chart
      sheet.chart(type: :column, from_column: 3, from_row: 0, to_column: 8, to_row: 12) do |c|
        c.title = "My Chart"
        c.series do |s|
          s.values = "Data!$A$1:$A$3"
        end
      end

      # image
      sheet.image(KitchenSinkWorkbook::MINIMAL_PNG, from_column: 4, from_row: 0, to_column: 6, to_row: 5)

      # styles
      sheet.style("mystyle", bold: true, font_size: 14)
      sheet.row(["Styled"], cell_styles: ["mystyle"])
    end

    assert_instance_of Xlsxrb::Elements::Workbook, wb.__send__(:finish)
  end

  def test_stream_writer_public_methods
    require "stringio"
    io = StringIO.new

    # Test block format
    Xlsxrb.write(io, strict_excel_mode: false) do |writer|
      writer.sheet("Sheet1") do |sheet|
        sheet.row(%w[A1 B1])
        sheet.row([])
        sheet.row([1, 2, 3])
      end

      writer.sheet("Sheet2")
    end

    assert io.size.positive?

    # Test manual open/close
    io2 = StringIO.new
    sw = Xlsxrb::StreamWriter.new(io2, strict_excel_mode: false)
    sw.sheet("Sheet1") do |s|
      s.row([1, 2])
    end
    sw.close
    sw.cleanup!
    assert io2.size.positive?
  end

  def test_chart_builder
    cb = Xlsxrb::ChartBuilder.new
    cb.type = :line
    cb.title = "Sales"
    cb.legend position: :bottom
    cb.plot_area(layout: "default")
    cb.chart_space(font: { bold: true })
    cb.style = 2
    cb.data_labels(show_value: true)
    cb.plot_visible_only = true
    cb.display_blanks_as = :gap
    cb.view_3d(rotation_x: 30)
    cb.category_axis(title: "Months")
    cb.value_axis(title: "Revenue")
    without_warnings { cb.show_legend_key = true }

    cb.series do |s|
      s.name = "Q1"
      s.categories = %w[Jan Feb]
      s.values = [10, 20]
      s.marker symbol: :circle
      s.fill color: "FF0000"
      s.line color: "FF0000"
      s.trendline type: :linear
      s.data_labels show_value: false
      s.smooth = true
      s.shape = :cone
      s.type = :bar
    end

    assert_equal :line, cb.options[:type]
    assert_equal "Sales", cb.options[:title]
    assert_equal 1, cb.options[:series].size
    assert_equal "Q1", cb.options[:series].first[:name]
  end

  def test_ooxml_writer
    require "tempfile"
    Tempfile.create(["test", ".xlsx"]) do |f|
      Xlsxrb::Ooxml::WorkbookWriter.write(
        f.path,
        sheets: [{ name: "Sheet1", rows: [], columns: [] }],
        shared_strings: [],
        shared_strings_index: {},
        styles: {}
      )
      assert File.exist?(f.path)
    end
  end

  test "Xlsxrb.write writes the format a conditional format carries without changing the stylesheet of the workbook" do
    elements = Xlsxrb::Elements
    bold = elements::ConditionalFormat.new(sqref: "A1:A3", type: :cell_is, operator: :greater_than, formulas: ["1"], priority: 1, font: { bold: true })
    red = elements::ConditionalFormat.new(sqref: "B1:B3", type: :cell_is, operator: :greater_than, formulas: ["1"], priority: 2, fill: { pattern_type: :solid, bg_color: "FFFF0000" })
    italic = elements::ConditionalFormat.new(sqref: "C1:C3", type: :cell_is, operator: :greater_than, formulas: ["1"], priority: 3, font: { italic: true })
    again = bold.with(sqref: "D1:D3", priority: 4)
    row = elements::Row.new(index: 0, cells: [elements::Cell.new(row_index: 0, column_index: 0, value: 5)])
    sheet = elements::Worksheet.new(name: "S", rows: [row], conditional_formats: [bold, red, italic, again])
    styles = elements::Styles.new(dxfs: [{ font: { italic: true } }])
    workbook = elements::Workbook.new(sheets: [sheet], styles: styles)

    2.times do
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
      assert_equal(
        [{ font: { italic: true } }, { font: { bold: true } }, { fill: { pattern_type: :solid, bg_color: { rgb: "FFFF0000" } } }],
        loaded.styles.differential_formats.map(&:to_h)
      )
      assert_equal({ "A1:A3" => 1, "B1:B3" => 2, "C1:C3" => 0, "D1:D3" => 1 }, loaded.sheet(0).conditional_formats.to_h { |cf| [cf.sqref, cf.differential_format_id] })
      assert_equal([{ font: { italic: true } }], workbook.styles.differential_formats.map(&:to_h))
      assert_same(styles, workbook.styles)
    end
  end

  test "first-class conditional_formatting and data_validations in Worksheet roundtrip" do
    wb = Xlsxrb.build do |w|
      w.sheet("Sheet1") do |s|
        s.row([50, 5])
        s.conditional_format("A1:A10", type: :cell_is, operator: :greater_than, formulas: "100")
        s.data_validation("B1:B10", type: :whole, operator: :between, formula1: "1", formula2: "10")
      end
    end

    ws = wb.sheet(0)
    assert_equal 1, ws.conditional_formats.size
    assert_equal 1, ws.data_validations.size

    Tempfile.create(["cf_dv_test", ".xlsx"]) do |f|
      Xlsxrb.write(f.path, wb)
      reloaded_wb = Xlsxrb.load(f.path)
      reloaded_ws = reloaded_wb.sheet(0)
      assert_equal 1, reloaded_ws.conditional_formats.size
      assert_equal 1, reloaded_ws.data_validations.size
      assert_equal "A1:A10", reloaded_ws.conditional_formats.first.sqref
      assert_equal "B1:B10", reloaded_ws.data_validations.first.sqref
    end
  end

  test "Xlsxrb.read loads merged_cells and auto_filter onto Elements::Worksheet" do
    Tempfile.create(["merge_filter_test", ".xlsx"]) do |f|
      Xlsxrb.write(f.path) do |wb|
        wb.sheet("Sales") do |s|
          s.row(%w[Header1 Header2 Header3])
          s.row([1, 2, 3])
          s.merge("A1:B1")
          s.auto_filter = "A1:C2"
        end
      end

      # StreamSheet via block
      Xlsxrb.read(f.path) do |stream_sheet|
        assert_equal(["A1:B1"], stream_sheet.merged_cells)
        assert_equal("A1:C2", stream_sheet.auto_filter)

        # Elements::Worksheet via load
        loaded_ws = stream_sheet.load
        assert_kind_of(Xlsxrb::Elements::Worksheet, loaded_ws)
        assert_equal(["A1:B1"], loaded_ws.merged_cells)
        assert_equal("A1:C2", loaded_ws.auto_filter)
      end

      # Elements::Workbook via load
      loaded_wb = Xlsxrb.load(f.path)
      assert_equal(["A1:B1"], loaded_wb.sheet(0).merged_cells)
      assert_equal("A1:C2", loaded_wb.sheet(0).auto_filter)
    end
  end

  test "Xlsxrb top-level date and time serial conversion utilities" do
    d = Date.new(2026, 1, 1)
    s = Xlsxrb.date_to_serial(d)
    assert_equal(46_023, s)
    assert_equal(d, Xlsxrb.serial_to_date(s))

    t = Time.utc(2026, 1, 1, 12, 0, 0)
    st = Xlsxrb.time_to_serial(t)
    assert_in_delta(46_023.5, st, 1e-6)
    assert_equal(t, Xlsxrb.serial_to_time(st))

    # 1904 date system
    s04 = Xlsxrb.date_to_serial(d, date1904: true)
    assert_equal(44_561, s04)
    assert_equal(d, Xlsxrb.serial_to_date(s04, date1904: true))

    st04 = Xlsxrb.time_to_serial(t, date1904: true)
    assert_in_delta(44_561.5, st04, 1e-6)
    assert_equal(t, Xlsxrb.serial_to_time(st04, date1904: true))

    # valid_serial? validation
    assert_true(Xlsxrb.valid_serial?(s))
    assert_false(Xlsxrb.valid_serial?(-1))
    assert_false(Xlsxrb.valid_serial?(d))
    assert_true(Xlsxrb.valid_serial?(s04, date1904: true))
    assert_false(Xlsxrb.valid_serial?(3_000_000, date1904: true))
    assert_true(Xlsxrb.valid_serial?(2_958_465))
    assert_false(Xlsxrb.valid_serial?(2_958_465, date1904: true))

    warnings = capture_warnings do
      assert_true(Xlsxrb.valid_excel_date?(s))
      assert_false(Xlsxrb.valid_excel_date?(-1))
      assert_true(Xlsxrb.valid_excel_date?(s04, date1904: true))
      assert_false(Xlsxrb.valid_excel_date?(2_958_465, date1904: true))
    end
    assert_equal(4, warnings.scan("Xlsxrb.valid_excel_date? is deprecated and will be removed in 0.4.0; use Xlsxrb.valid_serial? instead.").size)

    # Strict type separation (Date vs Time/DateTime)
    assert_instance_of(Integer, s)
    assert_instance_of(Float, st)
    assert_in_delta(46_023.5, Xlsxrb.time_to_serial(DateTime.new(2026, 1, 1, 12, 0, 0)), 1e-6)

    unless defined?(RBS::Test)
      assert_raise_message(/date_to_serial expects a Date/) { Xlsxrb.date_to_serial(t) }
      assert_raise_message(/date_to_serial expects a Date/) { Xlsxrb.date_to_serial(DateTime.new(2026, 1, 1, 12, 0, 0)) }
      assert_raise_message(/date_to_serial expects a Date/) { Xlsxrb.date_to_serial("2026-01-01") }
      assert_raise_message(/time_to_serial expects a Time or DateTime/) { Xlsxrb.time_to_serial(d) }
      assert_raise_message(/time_to_serial expects a Time or DateTime/) { Xlsxrb.time_to_serial("2026-01-01") }
    end

    assert_raise_message(/Excel serial date must be finite/) { Xlsxrb.serial_to_time(Float::NAN) }
    assert_raise_message(/Excel serial date must be finite/) { Xlsxrb.serial_to_time(Float::INFINITY) }
  end

  test "Xlsxrb.serial_to_date and serial_to_time raise ArgumentError for a serial that is not a real number" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    ["46023", nil, :a, [46_023], Date.new(2026, 1, 1), Time.utc(2026, 1, 1), true, Complex(46_023, 0)].each do |serial|
      assert_raise(ArgumentError.new("serial_to_date expects a real number, got #{serial.class}")) { Xlsxrb.serial_to_date(serial) }
      assert_raise(ArgumentError.new("serial_to_time expects a real number, got #{serial.class}")) { Xlsxrb.serial_to_time(serial, date1904: true) }
      assert_false(Xlsxrb.valid_serial?(serial))
    end
  end

  test "Xlsxrb.serial_to_date and serial_to_time take every kind of real number" do
    [46_023, 46_023.5, Rational(92_047, 2), BigDecimal("46023.5")].each do |serial|
      assert_equal(Date.new(2026, 1, 1), Xlsxrb.serial_to_date(serial))
      assert_equal(Time.utc(2026, 1, 1, serial.integer? ? 0 : 12), Xlsxrb.serial_to_time(serial))
      assert_true(Xlsxrb.valid_serial?(serial))
    end
    assert_raise(ArgumentError.new("Excel serial date cannot be NaN")) { Xlsxrb.serial_to_date(Float::NAN) }
    assert_raise(ArgumentError.new("Excel serial date must be non-negative")) { Xlsxrb.serial_to_date(-1) }
  end

  test "Xlsxrb.write returns in-memory binary string when target is omitted" do
    # Streaming block with omitted target
    data1 = Xlsxrb.write do |w|
      w.sheet("Items") do |s|
        s.row(%w[Header1 Header2])
        s << ["Val1", 10] << ["Val2", 20]
      end
    end

    assert_kind_of(String, data1)
    assert(data1.start_with?("PK\x03\x04"))
    wb1 = Xlsxrb.load(StringIO.new(data1))
    sheet1 = wb1.sheet(0)
    assert_equal("Items", sheet1.name)
    assert_equal("Header1", sheet1["A1"]&.value)
    assert_equal("Val1", sheet1["A2"]&.value)
    assert_equal(10, sheet1["B2"]&.value)
    assert_equal("Val2", sheet1["A3"]&.value)
    assert_equal(20, sheet1["B3"]&.value)

    # In-memory workbook with omitted target
    wb_in = Xlsxrb.build do |w|
      w.sheet("DOM") do |s|
        s.row(["DOM_A", 100])
        s << ["DOM_B", 200] << ["DOM_C", 300]
      end
    end
    data2 = Xlsxrb.write(wb_in)
    assert_kind_of(String, data2)
    assert(data2.start_with?("PK\x03\x04"))
    wb2 = Xlsxrb.load(StringIO.new(data2))
    sheet2 = wb2.sheet(0)
    assert_equal("DOM", sheet2.name)
    assert_equal("DOM_A", sheet2["A1"]&.value)
    assert_equal(100, sheet2["B1"]&.value)
    assert_equal("DOM_B", sheet2["A2"]&.value)
    assert_equal(200, sheet2["B2"]&.value)
    assert_equal("DOM_C", sheet2["A3"]&.value)
    assert_equal(300, sheet2["B3"]&.value)
  end

  test "sheet_format configured via build and streaming write round-trips correctly" do
    # 1. Via Xlsxrb.build
    wb_built = Xlsxrb.build do |w|
      w.sheet("Formatted") do |s|
        s.sheet_format(default_row_height: 24.5, default_column_width: 18.0, outline_level_row: 2)
        s.row(["Header 1", "Header 2"])
      end
    end

    assert_equal(24.5, wb_built.sheet(0).sheet_format.default_row_height)
    assert_equal(18.0, wb_built.sheet(0).sheet_format.default_column_width)
    assert_equal(2, wb_built.sheet(0).sheet_format.outline_level_row)

    # Write and read back
    data = Xlsxrb.write(wb_built)
    Xlsxrb.read(StringIO.new(data)) do |stream_sheet|
      assert_equal(24.5, stream_sheet.sheet_format.default_row_height)
      assert_equal(18.0, stream_sheet.sheet_format.default_column_width)
      assert_equal(2, stream_sheet.sheet_format.outline_level_row)

      loaded_sheet = stream_sheet.load
      assert_equal(24.5, loaded_sheet.sheet_format.default_row_height)
      assert_equal(18.0, loaded_sheet.sheet_format.default_column_width)
      assert_equal(2, loaded_sheet.sheet_format.outline_level_row)
    end

    # 2. Via streaming Xlsxrb.write
    stream_data = Xlsxrb.write do |w|
      w.sheet("StreamFormat") do |s|
        s.sheet_format(default_row_height: 30.0, default_column_width: 12.5)
        s.row(%w[Val1 Val2])
      end
    end

    Xlsxrb.read(StringIO.new(stream_data)) do |stream_sheet2|
      assert_equal(30.0, stream_sheet2.sheet_format.default_row_height)
      assert_equal(12.5, stream_sheet2.sheet_format.default_column_width)
      assert_equal(30.0, stream_sheet2.load.sheet_format.default_row_height)
      assert_equal(12.5, stream_sheet2.load.sheet_format.default_column_width)
    end
  end

  test "protected_range and cell_watch configured via build and streaming write round-trips correctly" do
    # 1. Via Xlsxrb.build
    wb_built = Xlsxrb.build do |w|
      w.sheet("ProtectedSheet") do |s|
        s.protected_range("Range1", "A1:B10", legacy_password_hash: "CCEE", security_descriptor: "O:BAG:BAD:")
        s.protected_range("Range2", "C1:D5", password: "modern_password")
        s.cell_watch("A1")
        s.cell_watch("B10")
        s.row(%w[A B C D])
      end
    end

    built_sheet = wb_built.sheet(0)
    assert_equal(2, built_sheet.protected_ranges.size)
    assert_equal("Range1", built_sheet.protected_ranges[0].name)
    assert_equal("A1:B10", built_sheet.protected_ranges[0].sqref)
    assert_equal("CCEE", built_sheet.protected_ranges[0].legacy_password_hash)
    assert_equal("O:BAG:BAD:", built_sheet.protected_ranges[0].security_descriptor)
    assert_equal("Range2", built_sheet.protected_ranges[1].name)
    assert_equal("C1:D5", built_sheet.protected_ranges[1].sqref)
    assert_equal("SHA-512", built_sheet.protected_ranges[1].algorithm_name)
    assert_not_nil(built_sheet.protected_ranges[1].hash_value)

    assert_equal(%w[A1 B10], built_sheet.cell_watches)

    # Write and read back
    data = Xlsxrb.write(wb_built)
    Xlsxrb.read(StringIO.new(data)) do |stream_sheet|
      assert_equal(2, stream_sheet.protected_ranges.size)
      assert_equal("Range1", stream_sheet.protected_ranges[0].name)
      assert_equal("A1:B10", stream_sheet.protected_ranges[0].sqref)
      assert_equal("CCEE", stream_sheet.protected_ranges[0].legacy_password_hash)
      assert_equal("O:BAG:BAD:", stream_sheet.protected_ranges[0].security_descriptor)
      assert_equal("Range2", stream_sheet.protected_ranges[1].name)
      assert_equal("C1:D5", stream_sheet.protected_ranges[1].sqref)
      assert_equal("SHA-512", stream_sheet.protected_ranges[1].algorithm_name)
      assert_equal(%w[A1 B10], stream_sheet.cell_watches)

      loaded_sheet = stream_sheet.load
      assert_equal(2, loaded_sheet.protected_ranges.size)
      assert_equal("Range1", loaded_sheet.protected_ranges[0].name)
      assert_equal("A1:B10", loaded_sheet.protected_ranges[0].sqref)
      assert_equal("CCEE", loaded_sheet.protected_ranges[0].legacy_password_hash)
      assert_equal("O:BAG:BAD:", loaded_sheet.protected_ranges[0].security_descriptor)
      assert_equal(%w[A1 B10], loaded_sheet.cell_watches)
    end

    # Re-write loaded workbook and verify attributes remain in XML and on reload
    rewritten = Xlsxrb.write(Xlsxrb.load(StringIO.new(data)))
    reloaded = Xlsxrb.load(StringIO.new(rewritten))
    assert_equal("CCEE", reloaded.sheet(0).protected_ranges[0].legacy_password_hash)
    assert_equal("O:BAG:BAD:", reloaded.sheet(0).protected_ranges[0].security_descriptor)

    # 2. Via streaming Xlsxrb.write
    stream_data = Xlsxrb.write do |w|
      w.sheet("StreamProtected") do |s|
        s.protected_range("StreamRange", "B2:F20")
        s.cell_watch("C3")
        s.row(%w[Stream Row])
      end
    end

    Xlsxrb.read(StringIO.new(stream_data)) do |ss|
      assert_equal(1, ss.protected_ranges.size)
      assert_equal("StreamRange", ss.protected_ranges[0].name)
      assert_equal("B2:F20", ss.protected_ranges[0].sqref)
      assert_equal(["C3"], ss.cell_watches)

      ls = ss.load
      assert_equal(1, ls.protected_ranges.size)
      assert_equal("StreamRange", ls.protected_ranges[0].name)
      assert_equal(["C3"], ls.cell_watches)
    end
  end

  test "table and data_validation block forms configure options and round-trip correctly" do
    # 1. Via Xlsxrb.build
    wb_built = Xlsxrb.build do |w|
      w.sheet("BlockConfig") do |s|
        s.table("A1:C5") do |t|
          t.column "ID"
          t.column "Name"
          t.column "Score"
          t.name = "ScoreTable"
          t.style_info = { name: "TableStyleMedium2", show_row_stripes: true }
        end

        s.data_validation("B2:B5") do |dv|
          dv.type = :list
          dv.formula1 = '"Alice,Bob,Charlie"'
          dv.allow_blank = true
          dv.error_title = "Invalid Name"
          dv.error = "Select a valid student name"
        end

        s.row(%w[ID Name Score])
        s.row([1, "Alice", 95])
        s.row([2, "Bob", 88])
      end
    end

    built_sheet = wb_built.sheet(0)
    assert_equal(1, built_sheet.tables.size)
    table_cfg = built_sheet.tables.first
    assert_equal("A1:C5", table_cfg.ref)
    assert_equal(%w[ID Name Score], table_cfg.columns.map(&:name))
    assert_equal("ScoreTable", table_cfg.name)
    assert_equal("TableStyleMedium2", table_cfg.style_info.name)
    assert_equal(true, table_cfg.style_info.show_row_stripes?)

    assert_equal(1, built_sheet.data_validations.size)
    dv_cfg = built_sheet.data_validations.first
    assert_equal("B2:B5", dv_cfg.sqref)
    assert_equal(:list, dv_cfg.type)
    assert_equal('"Alice,Bob,Charlie"', dv_cfg.formula1)
    assert_true(dv_cfg.allow_blank?)
    assert_equal("Invalid Name", dv_cfg.error_title)
    assert_equal("Select a valid student name", dv_cfg.error)

    # Write and read back
    data = Xlsxrb.write(wb_built)
    Xlsxrb.read(StringIO.new(data)) do |stream_sheet|
      assert_equal(1, stream_sheet.tables.size)
      assert_equal("ScoreTable", stream_sheet.tables.first.name)
      assert_equal("A1:C5", stream_sheet.tables.first.ref)

      assert_equal(1, stream_sheet.data_validations.size)
      assert_equal("B2:B5", stream_sheet.data_validations.first.sqref)
      assert_equal(:list, stream_sheet.data_validations.first.type)
    end

    # 2. Via streaming Xlsxrb.write
    stream_data = Xlsxrb.write do |w|
      w.sheet("StreamBlock") do |s|
        s.table("A1:B3") do |t|
          t.columns = %w[Key Value]
          t.style_info = "TableStyleLight1"
        end
        s.data_validation("B2:B3") do |dv|
          dv.type = :whole
          dv.operator = :greater_than
          dv.formula1 = "0"
        end
        s.row(%w[Key Value])
        s.row(["K1", 10])
      end
    end

    Xlsxrb.read(StringIO.new(stream_data)) do |wb_stream_sheet|
      assert_equal(1, wb_stream_sheet.tables.size)
      assert_equal("A1:B3", wb_stream_sheet.tables.first.ref)
      assert_equal(1, wb_stream_sheet.data_validations.size)
      assert_equal("B2:B3", wb_stream_sheet.data_validations.first.sqref)
    end

    # 3. Validation errors
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("Err") { |s| s.table("A1:B2") { |_t| nil } } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("Err") { |s| s.data_validation { |_dv| nil } } }
    end
  end

  test "Xlsxrb.load and Ooxml::Reader exclude chartsheets from worksheet enumeration" do
    buf = StringIO.new
    buf.binmode
    Xlsxrb::Ooxml::ZipWriter.open(buf) do |zw|
      zw.add_entry("[Content_Types].xml", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
        </Types>
      XML
      zw.add_entry("_rels/.rels", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>
      XML
      zw.add_entry("xl/workbook.xml", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <sheets>
            <sheet name="Chart1" sheetId="1" r:id="rId1"/>
            <sheet name="DataSheet" sheetId="2" r:id="rId2"/>
          </sheets>
        </workbook>
      XML
      zw.add_entry("xl/_rels/workbook.xml.rels", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/>
          <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
        </Relationships>
      XML
      zw.add_entry("xl/chartsheets/sheet1.xml", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetViews><sheetView workbookViewId="0"/></sheetViews>
          <drawing r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
        </chartsheet>
      XML
      zw.add_entry("xl/worksheets/sheet1.xml", <<~XML)
        <?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData>
            <row r="1"><c r="A1"><v>42</v></c></row>
          </sheetData>
        </worksheet>
      XML
    end

    raw_bytes = buf.string.b

    # 1. Xlsxrb.load
    wb = Xlsxrb.load(StringIO.new(raw_bytes))
    assert_equal(["DataSheet"], wb.sheets.map(&:name))
    assert_equal([[42]], wb.sheet("DataSheet").each_row_values.to_a)
    assert_equal(1, wb.unmapped_data[:non_worksheet_sheets].size)
    assert_equal("Chart1", wb.unmapped_data[:non_worksheet_sheets].first[:name])

    # 2. Ooxml::Reader
    Tempfile.create(["chartsheet_test", ".xlsx"]) do |tmp|
      tmp.binmode
      tmp.write(raw_bytes)
      tmp.flush

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal(["DataSheet"], reader.sheet_names)
      assert_equal({ "A1" => 42 }, reader.cells)
    end
  end

  # --- sheet_name & Validation ---

  test "Xlsxrb.sanitize_sheet_name public facade" do
    assert_equal("Sales_2026", Xlsxrb.sanitize_sheet_name("Sales:2026"))
    assert_equal("History_", Xlsxrb.sanitize_sheet_name("History"))
  end

  test "Xlsxrb.truncate_cell_text makes text that strict_excel_mode rejects fit in a cell" do
    emoji = [0x1F600].pack("U")
    text = "a#{emoji * 20_000}"
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.row([text]) } } }

    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S") { |s| s.row([Xlsxrb.truncate_cell_text(text)]) } }
    assert_equal("a#{emoji * 16_383}", Xlsxrb.load(StringIO.new(io.string)).sheets.first.rows.first.cells.first.value)
  end

  test "StreamWriter#sheet_names reports workbook sheets and WorksheetProxy#name reports sheet name" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      assert_equal([], w.sheet_names)
      w.sheet("Sheet1") do |s|
        s.row(["Hello"])
        assert_equal("Sheet1", s.name)
      end
      assert_equal(["Sheet1"], w.sheet_names)

      name = Xlsxrb.sanitize_sheet_name("Sales: 2026")
      assert_equal("Sales_ 2026", name)
      w.sheet(name) do |s|
        s.row([1])
        assert_equal("Sales_ 2026", s.name)
      end
      assert_equal(["Sheet1", "Sales_ 2026"], w.sheet_names)
    end

    wb = Xlsxrb.load(StringIO.new(io.string.b))
    assert_equal(["Sheet1", "Sales_ 2026"], wb.sheets.map(&:name))
  end

  test "WorkbookBuilder#sheet_names reports in-memory workbook sheets" do
    wb = Xlsxrb.build do |w|
      assert_equal([], w.sheet_names)
      w.sheet("Summary") do |s|
        s.row([1])
        assert_equal(["Summary"], w.sheet_names)
      end
      assert_equal(["Summary"], w.sheet_names)

      name = Xlsxrb.sanitize_sheet_name("Data [Q1]")
      assert_equal("Data _Q1_", name)
      w.sheet(name) { |s| s.row([2]) }
      assert_equal(["Summary", "Data _Q1_"], w.sheet_names)
    end
    assert_equal(["Summary", "Data _Q1_"], wb.sheets.map(&:name))
  end

  test "StreamWriter#sheet and WorkbookBuilder#sheet enforce Excel restrictions on colon, quotes, duplicates, and History" do
    # StreamWriter
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("Bad:Name") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("'BadQuote") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("BadQuote'") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("History") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("history") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("Sales") { |s| s.row([1]) }
        w.sheet("sales") { |s| s.row([2]) }
      end
    end

    # Default consecutive sheet numbering in StreamWriter
    default_io = StringIO.new
    Xlsxrb.write(default_io) do |w|
      w.sheet { |s| s.row([1]) }
      w.sheet { |s| s.row([2]) }
    end
    assert_equal(%w[Sheet1 Sheet2], Xlsxrb.load(StringIO.new(default_io.string.b)).sheets.map(&:name))

    # WorkbookBuilder
    assert_raises(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("Bad:Name") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("'BadQuote") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("BadQuote'") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("History") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.build { |w| w.sheet("history") }
    end
    assert_raises(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("Sales") { |s| s.row([1]) }
        w.sheet("sales") { |s| s.row([2]) }
      end
    end
  end

  test "builder getter and setter methods are separated and return assigned values" do
    # 1. WorkbookBuilder
    Xlsxrb.build do |b|
      # active_sheet
      b.sheet("Sheet1") { |s| s.row([1]) }
      b.sheet("Sheet2") { |s| s.row([2]) }

      assert_nil b.active_sheet
      assert_equal "Sheet1", (b.active_sheet = "Sheet1")
      assert_equal "Sheet1", b.active_sheet
      assert_nil(b.active_sheet = nil)
      assert_nil b.active_sheet
      assert_equal "Sheet1", b.send(:active_sheet=, "Sheet1")
      assert_equal "Sheet1", b.active_sheet

      # first_sheet
      assert_nil b.first_sheet
      assert_equal "Sheet2", (b.first_sheet = "Sheet2")
      assert_equal "Sheet2", b.first_sheet
      assert_nil(b.first_sheet = nil)
      assert_nil b.first_sheet
      assert_equal "Sheet1", b.send(:first_sheet=, "Sheet1")
      assert_equal "Sheet1", b.first_sheet

      # show_sheet_tabs
      assert_equal true, b.show_sheet_tabs?
      assert_equal false, (b.show_sheet_tabs = false)
      assert_equal false, b.show_sheet_tabs?
      assert_nil(b.show_sheet_tabs = nil)
      assert_equal true, b.show_sheet_tabs?
      assert_equal false, b.send(:show_sheet_tabs=, false)

      # tab_ratio
      assert_nil b.tab_ratio
      assert_equal 500, (b.tab_ratio = 500)
      assert_equal 500, b.tab_ratio
      assert_nil(b.tab_ratio = nil)
      assert_nil b.tab_ratio
      assert_equal 600, b.send(:tab_ratio=, 600)

      # workbook_view and calc_properties
      assert_instance_of(Xlsxrb::Elements::WorkbookView, b.workbook_view)
      assert_nil(b.workbook_view(active_sheet_index: 0, tab_ratio: 550))
      assert_equal(0, b.active_sheet)
      assert_equal(550, b.tab_ratio)
      b.workbook_view = { first_sheet_index: 1, show_sheet_tabs: false }
      assert_nil(b.active_sheet)
      assert_equal(1, b.first_sheet)
      assert_false(b.show_sheet_tabs?)

      assert_instance_of(Xlsxrb::Elements::CalculationProperties, b.calculation_properties)
      assert_nil(b.calculation_properties(full_calculation_on_load: true))
      assert_true(b.calculation_properties.full_calculation_on_load?)
      b.calculation_properties = { full_calculation_on_load: false }
      assert_false(b.calculation_properties.full_calculation_on_load?)

      # code_name
      assert_nil b.code_name
      assert_equal "WBCode", (b.code_name = "WBCode")
      assert_equal "WBCode", b.code_name
      assert_nil(b.code_name = nil)
      assert_nil b.code_name
      assert_equal "WBCode3", b.send(:code_name=, "WBCode3")
    end

    # 2. WorksheetBuilder
    Xlsxrb.build do |b|
      b.sheet("Sheet1") do |s|
        # tab_color
        assert_nil s.tab_color
        assert_equal "FF0000", (s.tab_color = "FF0000")
        assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), s.tab_color
        assert_nil(s.tab_color = nil)
        assert_nil s.tab_color
        assert_equal Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), s.send(:tab_color=, "0000FF")

        # fit_to_page
        assert_equal false, s.fit_to_page?
        assert_equal true, (s.fit_to_page = true)
        assert_equal true, s.fit_to_page?
        assert_equal false, (s.fit_to_page = false)
        assert_equal false, s.fit_to_page?
        assert_nil(s.fit_to_page = nil)
        assert_equal false, s.fit_to_page?
        assert_equal true, s.send(:fit_to_page=, true)

        # code_name
        assert_nil s.code_name
        assert_equal "WSCode", (s.code_name = "WSCode")
        assert_equal "WSCode", s.code_name
        assert_nil(s.code_name = nil)
        assert_nil s.code_name
        assert_equal "WSCode3", s.send(:code_name=, "WSCode3")

        # sheet_calc_properties
        assert_nil s.sheet_calculation_properties
        assert_raises(ArgumentError) { s.sheet_properties(full_calc_on_load: true) }
        assert_nil s.sheet_calculation_properties(full_calculation_on_load: true)
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)
        calc_hash = { full_calculation_on_load: true }
        assert_equal calc_hash, (s.sheet_calculation_properties = calc_hash)
        assert_equal Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true), s.sheet_calculation_properties
        assert_nil(s.sheet_calculation_properties = nil)
        assert_nil s.sheet_calculation_properties
        assert_equal calc_hash, s.send(:sheet_calculation_properties=, calc_hash)
        s.sheet_calculation_properties = nil
        assert_nil s.sheet_calculation_properties(full_calculation_on_load: false)
        assert_false(s.sheet_calculation_properties.full_calculation_on_load?)
        assert_equal({}, (s.sheet_calculation_properties = {}))
        assert_false(s.sheet_calculation_properties.full_calculation_on_load?)
        calc_obj = Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true)
        s.sheet_calculation_properties = calc_obj
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)

        # phonetic_properties
        assert_nil s.phonetic_properties
        props = { font_id: 2, type: :hiragana }
        expected_props = { font_id: 2, type: "Hiragana" }
        assert_equal props, (s.phonetic_properties = props)
        assert_equal Xlsxrb::Elements::PhoneticProperties.new(**expected_props), s.phonetic_properties
        assert_nil(s.phonetic_properties = nil)
        assert_nil s.phonetic_properties
        assert_equal props, s.send(:phonetic_properties=, props)

        # background_image
        assert_nil s.background_image
        assert_nil(s.background_image = nil)
        assert_nil s.background_image
        assert_nil s.send(:background_image=, nil)

        # state
        assert_equal :visible, s.state
        assert_equal :hidden, (s.state = :hidden)
        assert_equal :hidden, s.state
        assert_equal :very_hidden, (s.state = :very_hidden)
        assert_equal :very_hidden, s.state
        assert_equal :visible, (s.state = :visible)
        assert_equal :visible, s.state
        assert_equal :visible, s.send(:state=, :visible)
        assert_raises(ArgumentError) { s.state = "visible" } unless defined?(RBS::Test)
        assert_raises(ArgumentError) { s.state = :invalid_state }

        # TableBuilder totals_row_count
        s.row([1, 2])
        s.table("A1:B1", columns: %w[A B]) do |t|
          assert_nil t.totals_row_count
          assert_equal false, t.totals_row_shown?
          refute_respond_to(t, :totals_row?)
          refute_respond_to(t, :totals_row=)

          assert_equal 0, (t.totals_row_count = 0)
          assert_equal 0, t.totals_row_count
          assert_equal false, t.totals_row_shown?
          assert_equal 1, (t.totals_row_count = 1)
          assert_equal true, t.totals_row_shown?
          assert_equal 1, t.totals_row_count
          assert_equal 1, t.send(:totals_row_count=, 1)

          # TableBuilder boolean predicate accessors
          without_warnings do
            assert_equal false, t.show_row_stripes?
            t.show_row_stripes = true
            assert_equal true, t.show_row_stripes?

            assert_equal false, t.show_column_stripes?
            t.show_column_stripes = true
            assert_equal true, t.show_column_stripes?

            assert_equal false, t.show_first_column?
            t.show_first_column = true
            assert_equal true, t.show_first_column?

            assert_equal false, t.show_last_column?
            t.show_last_column = true
            assert_equal true, t.show_last_column?
          end

          assert_equal true, t.auto_filter?
          t.auto_filter = false
          assert_equal false, t.auto_filter?
        end
      end

      b.sheet("ColsOnly") do |s|
        s.print_titles(columns: "A:B")
        s.row([1])
      end
    end

    # 3. StreamWriter
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      # workbook-level setters on StreamWriter
      assert_nil w.active_sheet
      assert_equal "S1", (w.active_sheet = "S1")
      assert_equal "S1", w.active_sheet
      assert_nil(w.active_sheet = nil)
      assert_nil w.active_sheet
      assert_equal "S2", w.send(:active_sheet=, "S2")
      assert_equal "S1", w.send(:active_sheet=, "S1")

      assert_nil w.first_sheet
      assert_equal "S1", (w.first_sheet = "S1")
      assert_nil(w.first_sheet = nil)
      assert_nil w.first_sheet
      assert_equal "S1", w.send(:first_sheet=, "S1")

      assert_equal true, w.show_sheet_tabs?
      assert_equal false, (w.show_sheet_tabs = false)
      assert_equal false, w.show_sheet_tabs?
      assert_nil(w.show_sheet_tabs = nil)
      assert_equal true, w.show_sheet_tabs?
      assert_equal true, w.send(:show_sheet_tabs=, true)

      assert_nil w.tab_ratio
      assert_equal 400, (w.tab_ratio = 400)
      assert_nil(w.tab_ratio = nil)
      assert_nil w.tab_ratio
      assert_equal 500, w.send(:tab_ratio=, 500)

      assert_instance_of(Xlsxrb::Elements::WorkbookView, w.workbook_view)
      assert_nil(w.workbook_view(first_sheet_index: 0, show_sheet_tabs: false))
      assert_equal(0, w.first_sheet)
      assert_false(w.show_sheet_tabs?)
      w.workbook_view = {}
      assert_nil(w.first_sheet)
      assert_true(w.show_sheet_tabs?)

      assert_instance_of(Xlsxrb::Elements::CalculationProperties, w.calculation_properties)
      assert_nil(w.calculation_properties(full_calculation_on_load: true))
      assert_true(w.calculation_properties.full_calculation_on_load?)
      w.calculation_properties = { full_calculation_on_load: false }
      assert_false(w.calculation_properties.full_calculation_on_load?)

      # sheet proxy setters
      s1_proxy = nil
      s2_proxy = nil
      w.sheet("S1") do |s|
        s1_proxy = s
        assert_nil s.tab_color
        assert_equal "AABBCC", (s.tab_color = "AABBCC")
        assert_equal Xlsxrb::Elements::Color.new(rgb: "FFAABBCC"), s.tab_color
        assert_nil(s.tab_color = nil)
        assert_nil s.tab_color
        assert_equal Xlsxrb::Elements::Color.new(rgb: "FF112233"), s.send(:tab_color=, "112233")

        assert_equal false, s.fit_to_page?
        assert_equal true, (s.fit_to_page = true)
        assert_equal true, s.fit_to_page?
        assert_equal false, (s.fit_to_page = false)
        assert_equal false, s.fit_to_page?
        assert_nil(s.fit_to_page = nil)
        assert_equal false, s.fit_to_page?
        assert_equal true, s.send(:fit_to_page=, true)

        assert_nil s.code_name
        assert_equal "StreamCode", (s.code_name = "StreamCode")
        assert_equal "StreamCode", s.code_name
        assert_nil(s.code_name = nil)
        assert_nil s.code_name
        assert_equal "StreamCode2", s.send(:code_name=, "StreamCode2")

        calc_hash = { full_calculation_on_load: true }
        assert_nil s.sheet_calculation_properties
        assert_raises(ArgumentError) { s.sheet_properties(full_calc_on_load: true) }
        assert_nil s.sheet_calculation_properties(full_calculation_on_load: true)
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)
        assert_equal calc_hash, (s.sheet_calculation_properties = calc_hash)
        assert_equal Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true), s.sheet_calculation_properties
        assert_nil(s.sheet_calculation_properties = nil)
        assert_nil s.sheet_calculation_properties
        assert_equal calc_hash, s.send(:sheet_calculation_properties=, calc_hash)
        s.sheet_calculation_properties = nil
        assert_nil s.sheet_calculation_properties(full_calculation_on_load: false)
        assert_false(s.sheet_calculation_properties.full_calculation_on_load?)
        assert_equal({}, (s.sheet_calculation_properties = {}))
        assert_false(s.sheet_calculation_properties.full_calculation_on_load?)
        calc_obj = Xlsxrb::Elements::SheetCalculationProperties.new(full_calc_on_load: true)
        s.sheet_calculation_properties = calc_obj
        assert_true(s.sheet_calculation_properties.full_calculation_on_load?)

        # print_area & print_titles on WorksheetProxy
        assert_nil s.print_area
        assert_equal "A1:B2", (s.print_area = "A1:B2")
        assert_equal "A1:B2", s.print_area
        assert_nil s.print_titles
        s.print_titles = { columns: "A:B" }
        assert_equal Xlsxrb::Elements::PrintTitles.new(columns: "A:B"), s.print_titles
        without_warnings { s.print_titles(rows: "1:1") }
        assert_equal Xlsxrb::Elements::PrintTitles.new(rows: "1:1", columns: "A:B"), s.print_titles
        without_warnings { s.print_titles = Xlsxrb::Elements::PrintTitles.new(rows: "2:2") }
        assert_equal Xlsxrb::Elements::PrintTitles.new(rows: "2:2", columns: "A:B"), s.print_titles
        assert_nil(s.print_titles = nil)
        assert_nil s.print_titles

        props = { font_id: 3, type: :hiragana }
        expected_props = { font_id: 3, type: "Hiragana" }
        assert_nil s.phonetic_properties
        assert_equal props, (s.phonetic_properties = props)
        assert_equal Xlsxrb::Elements::PhoneticProperties.new(**expected_props), s.phonetic_properties
        assert_nil(s.phonetic_properties = nil)
        assert_nil s.phonetic_properties
        assert_equal props, s.send(:phonetic_properties=, props)

        assert_nil s.background_image
        assert_nil(s.background_image = nil)
        assert_nil s.background_image
        assert_nil s.send(:background_image=, nil)

        # state on WorksheetProxy
        assert_equal :visible, s.state
        assert_equal :hidden, (s.state = :hidden)
        assert_equal :hidden, s.state
        assert_equal :very_hidden, (s.state = :very_hidden)
        assert_equal :very_hidden, s.state
        assert_equal :visible, (s.state = :visible)
        assert_equal :visible, s.state
        assert_equal :visible, s.send(:state=, :visible)
        assert_raises(ArgumentError) { s.state = "visible" } unless defined?(RBS::Test)
        assert_raises(ArgumentError) { s.state = :invalid_state }

        s.row([1])
      end

      w.sheet("S2") do |s|
        s2_proxy = s
        s.row([2])
      end

      w.sheet("S3") do |s|
        s.row([3])
      end

      assert_equal "A1:B2", s1_proxy.print_area
      assert_nil s2_proxy.print_area
      assert_raises(Xlsxrb::Error) { s1_proxy.sheet_calculation_properties(full_calculation_on_load: true) }
    end
  end

  test "state= configures sheet visibility on WorksheetBuilder, StreamWriter, and WorksheetProxy and roundtrips" do
    wb1 = Xlsxrb.build do |b|
      b.sheet("VisibleSheet") { |s| s.row([1]) }
      b.sheet("HiddenSheet") do |s|
        s.state = :hidden
        s.row([2])
      end
      b.sheet("VeryHiddenSheet") do |s|
        s.state = :very_hidden
        s.row([3])
      end
    end
    assert_equal :visible, wb1.sheet(0).state
    assert_equal :hidden, wb1.sheet(1).state
    assert_equal :very_hidden, wb1.sheet(2).state

    data1 = Xlsxrb.write(wb1)
    wb1_read = Xlsxrb.load(StringIO.new(data1))
    assert_equal :visible, wb1_read.sheet(0).state
    assert_equal :hidden, wb1_read.sheet(1).state
    assert_equal :very_hidden, wb1_read.sheet(2).state

    data2 = Xlsxrb.write do |w|
      w.sheet("VisStream") { |s| s.row([1]) }
      w.sheet("HiddenProxy") do |s|
        s.state = :hidden
        s.row([2])
      end
      w.sheet("VeryHiddenProxy") do |s|
        s.state = :very_hidden
        s.row([3])
      end
    end
    wb2 = Xlsxrb.load(StringIO.new(data2))
    assert_equal :visible, wb2.sheet(0).state
    assert_equal :hidden, wb2.sheet(1).state
    assert_equal :very_hidden, wb2.sheet(2).state
  end

  test "merge accepts coordinate range string, row_range and column_range report 0-based bounds, and bracket access supports 2D indexing" do
    wb_dom = Xlsxrb.build do |b|
      b.sheet("Grid") do |s|
        s.row([10, 20, 30])
        s.skip_rows(1)
        s.row([nil, 50])
        s.merge("A1:C1")
      end
    end
    data = Xlsxrb.write(wb_dom)

    wb = Xlsxrb.load(StringIO.new(data))
    sheet = wb.sheet(0)

    # Merged cells roundtrip from range string
    assert_equal(["A1:C1"], sheet.merged_cells)

    # row_range and column_range
    assert_equal(0..2, sheet.row_range)
    assert_equal(0..2, sheet.column_range)

    # 2D bracket access and coordinate string access
    assert_equal(10, sheet[0, 0].value)
    assert_equal(20, sheet[0, 1].value)
    assert_equal(10, sheet[0, "A"].value)
    assert_equal(20, sheet[0, "B"].value)
    assert_equal(10, sheet["A1"].value)
    assert_equal(20, sheet["B1"].value)
    assert_nil(sheet[1, 0])
    assert_equal(50, sheet[2, 1].value)
    assert_equal(50, sheet[2, "B"].value)
    assert_equal(50, sheet["B3"].value)

    # Sparse row bracket access: row[col] accesses column index, not sparse array index
    row3 = sheet.row_at(2)
    assert_nil(row3[0])
    assert_equal(50, row3[1].value)
    assert_nil(row3["A"])
    assert_equal(50, row3["B"].value)
    assert_equal([nil, 50], row3.values)

    # StreamSheet dimension bounds and row_range/column_range (nil when no <dimension> tag is present)
    Xlsxrb.read(StringIO.new(data)) do |stream_sheet|
      assert_nil(stream_sheet.dimension)
      assert_nil(stream_sheet.row_range)
      assert_nil(stream_sheet.column_range)
      assert_equal(["A1:C1"], stream_sheet.merged_cells)
      assert_not_respond_to(stream_sheet, :[])
    end
  end

  def capture_stderr(&)
    capture_warnings(&)
  end

  test "Xlsxrb.parse_ref and parse_range ignore the markers of an absolute reference" do
    { "$A$1" => [0, 0], "$BC100" => [99, 54], "BC$100" => [99, 54], "$bc$100" => [99, 54], "$XFD$1048576" => [1_048_575, 16_383] }.each do |ref, cell|
      assert_equal(cell, Xlsxrb.parse_ref(ref), ref)
      assert_equal(Xlsxrb.parse_ref(ref.delete("$")), Xlsxrb.parse_ref(ref), ref)
      assert_equal([cell, cell], Xlsxrb.parse_range(ref), ref)
    end
    { "$A$1:$C$10" => [[0, 0], [9, 2]], "$C$10:A1" => [[0, 0], [9, 2]], "A$1:$C10" => [[0, 0], [9, 2]], "$B$2:$B$2" => [[1, 1], [1, 1]] }.each do |ref, range|
      assert_equal(range, Xlsxrb.parse_range(ref), ref)
    end

    ["$$A1", "A$$1", "$A$", "$1", "$", "A1$", "$A$0", "$A$1:$B$2", "Sheet1!$A$1", "$A$1\n"].each do |bad|
      assert_raise(ArgumentError.new("invalid cell reference: #{bad.inspect}")) { Xlsxrb.parse_ref(bad) }
    end
    ["$$A1:B2", "A1:$$B2", "$A$1:", ":$A$1", "$A$1:$B$2:$C$3", "$A:$B", "$1:$2", "Sheet1!$A$1:$B$2"].each do |bad|
      assert_raise(ArgumentError.new("invalid cell range: #{bad.inspect}")) { Xlsxrb.parse_range(bad) }
    end
  end

  test "Xlsxrb.column_index and Worksheet#[] ignore the markers of an absolute reference as parse_ref does" do
    { "$A" => 0, "$a" => 0, "$AA" => 26, "$XFD" => 16_383, :"$B" => 1 }.each do |column, index|
      assert_equal(index, Xlsxrb.column_index(column), column.inspect)
      assert_equal(Xlsxrb.column_index(column.to_s.delete("$")), Xlsxrb.column_index(column), column.inspect)
    end
    ["$$A", "$A$", "A$", "$", "$1", "$A1", "$A$1", " $A", "$A\n", "$-3"].each do |bad|
      assert_raise(ArgumentError.new("Invalid column letter: #{bad.inspect}")) { Xlsxrb.column_index(bad) }
    end
    assert_raise(ArgumentError.new('Column "$XFE" is beyond the last column, XFD (index 16383)')) { Xlsxrb.column_index("$XFE") }
    assert_raise(ArgumentError.new('Invalid column letter: "1"; pass an Integer for a column index')) { Xlsxrb.column_index("1") }
    assert_equal([0, 26, 5], [Xlsxrb.column_index("A"), Xlsxrb.column_index(:aa), Xlsxrb.column_index(5)])

    built = Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, 2]) } }
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    [built, loaded].each do |workbook|
      sheet = workbook.sheet("S")
      assert_equal([1, 2, 2, 2], [sheet["$A$1"].value, sheet["$B$1"].value, sheet["$b1"].value, sheet[:"B$1"].value])
      assert_same(sheet["B1"], sheet["$B$1"])
      assert_nil(sheet["$C$1"])
      # The cell that a reference parses to is the cell that the reference reads.
      row, column = Xlsxrb.parse_ref("$B$1")
      assert_same(sheet[row, column], sheet["$B$1"])
      assert_raise(ArgumentError.new('Invalid cell reference "$A$1:$B$1" in Worksheet#[]')) { sheet["$A$1:$B$1"] }
    end
  end

  test "Xlsxrb.parse_ref and parse_range take a Symbol as Worksheet#[] does" do
    assert_equal([0, 0], Xlsxrb.parse_ref(:A1))
    assert_equal([9, 2], Xlsxrb.parse_ref(:c10))
    assert_equal([0, 0], Xlsxrb.parse_ref(:"$A$1"))
    assert_equal([[0, 0], [0, 0]], Xlsxrb.parse_range(:A1))
    assert_equal([[0, 0], [9, 2]], Xlsxrb.parse_range(:"A1:C10"))
    assert_equal([[0, 0], [9, 2]], Xlsxrb.parse_range(:"$C$10:$A$1"))

    assert_raise(ArgumentError.new("invalid cell reference: :A")) { Xlsxrb.parse_ref(:A) }
    assert_raise(ArgumentError.new("invalid cell reference: :\"A1:B2\"")) { Xlsxrb.parse_ref(:"A1:B2") }
    assert_raise(ArgumentError.new("invalid cell range: :\"\"")) { Xlsxrb.parse_range(:"") }
    assert_raise(ArgumentError.new("invalid cell range: :\"A1:\"")) { Xlsxrb.parse_range(:"A1:") }
    unless defined?(RBS::Test)
      [nil, 5, ["A1"], 1.5].each do |bad|
        assert_raise(ArgumentError.new("invalid cell reference: #{bad.inspect}")) { Xlsxrb.parse_ref(bad) }
        assert_raise(ArgumentError.new("invalid cell range: #{bad.inspect}")) { Xlsxrb.parse_range(bad) }
      end
    end
  end

  test "cell_to_ref, column_letter, and range_to_ref raise ArgumentError for an index that is not an Integer" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    row = ->(value) { ArgumentError.new("Row index must be an Integer, got #{value.inspect}") }
    column = ->(value) { ArgumentError.new("Column index must be a non-negative Integer, got #{value.inspect}") }
    [nil, "0", "A", :a, 1.5, 1.0, [], true].each do |bad|
      assert_raise(row.call(bad)) { Xlsxrb.cell_to_ref(bad, 0) }
      assert_raise(column.call(bad)) { Xlsxrb.cell_to_ref(0, bad) }
      assert_raise(column.call(bad)) { Xlsxrb.column_letter(bad) }
      assert_raise(row.call(bad)) { Xlsxrb.range_to_ref([[bad, 0], [1, 1]]) }
      assert_raise(row.call(bad)) { Xlsxrb.range_to_ref([[0, 0], [bad, 1]]) }
      assert_raise(column.call(bad)) { Xlsxrb.range_to_ref([[0, bad], [1, 1]]) }
      assert_raise(column.call(bad)) { Xlsxrb.range_to_ref([[0, 0], [1, bad]]) }
    end
    ["0", :a, 1.5, true].each do |bad|
      assert_raise(row.call(bad)) { Xlsxrb.range_to_ref(bad, 0, 1, 1) }
      assert_raise(column.call(bad)) { Xlsxrb.range_to_ref(0, bad, 1, 1) }
      assert_raise(row.call(bad)) { Xlsxrb.range_to_ref(0, 0, bad, 1) }
      assert_raise(column.call(bad)) { Xlsxrb.range_to_ref(0, 0, 1, bad) }
    end
    # The row is looked at first, as it comes first.
    assert_raise(row.call(nil)) { Xlsxrb.cell_to_ref(nil, nil) }
    assert_raise(row.call(nil)) { Xlsxrb.range_to_ref(nil) }

    [[], [[0, 0]], [0, 0, 1, 1], [[0, 0], 1], [nil, [0, 0]], %w[A1 B2]].each do |bounds|
      message = "Invalid range bounds: #{bounds.inspect} (expected [[top_row, left_column], [bottom_row, right_column]])"
      assert_raise(ArgumentError.new(message)) { Xlsxrb.range_to_ref(bounds) }
    end

    # The numbers that were taken are taken as before, and the bounds left out are those of the first cell.
    assert_equal(%w[A0 A1048578 XFE1], without_warnings { [Xlsxrb.cell_to_ref(-1, 0), Xlsxrb.cell_to_ref(1_048_577, 0), Xlsxrb.cell_to_ref(0, 16_384)] })
    assert_equal("A3", Xlsxrb.range_to_ref(2))
    assert_equal("B3", Xlsxrb.range_to_ref(2, 1))
    assert_equal("A1:B2", Xlsxrb.range_to_ref(0, nil, 1, 1))
    assert_equal("A1:B1", Xlsxrb.range_to_ref(0, 0, nil, 1))
    assert_equal("A1:A2", Xlsxrb.range_to_ref(0, 0, 1, nil))
  end

  test "the coordinate functions warn once for a row or a column outside a worksheet, and return what they returned" do
    outside = lambda do |ref, function|
      "#{ref} is outside a worksheet, whose last cell is XFD1048576 (row index 1048575, column index 16383). " \
        "Xlsxrb.#{function} will raise ArgumentError for it in version 0.4.0."
    end
    assert_deprecated(outside.call("XFE1", "parse_ref")) { assert_equal([0, 16_384], Xlsxrb.parse_ref("XFE1")) }
    assert_deprecated(outside.call("$A$1048577", "parse_ref")) { assert_equal([1_048_576, 0], Xlsxrb.parse_ref(:"$A$1048577")) }
    assert_deprecated(outside.call("A1:XFE2", "parse_range")) { assert_equal([[0, 0], [1, 16_384]], Xlsxrb.parse_range("A1:XFE2")) }
    assert_deprecated(outside.call("A1048577:A1", "parse_range")) { assert_equal([[0, 0], [1_048_576, 0]], Xlsxrb.parse_range("A1048577:A1")) }
    assert_deprecated(outside.call("XFE1048577", "parse_range")) { assert_equal([[1_048_576, 16_384]] * 2, Xlsxrb.parse_range("XFE1048577")) }
    assert_deprecated(outside.call("A1048577", "cell_to_ref")) { assert_equal("A1048577", Xlsxrb.cell_to_ref(1_048_576, 0)) }
    assert_deprecated(outside.call("XFE1", "cell_to_ref")) { assert_equal("XFE1", Xlsxrb.cell_to_ref(0, 16_384)) }
    assert_deprecated(outside.call("A0", "cell_to_ref")) { assert_equal("A0", Xlsxrb.cell_to_ref(-1, 0)) }
    assert_deprecated(outside.call("XFE", "column_letter")) { assert_equal("XFE", Xlsxrb.column_letter(16_384)) }
    assert_deprecated(outside.call("A1:XFE1048577", "range_to_ref")) { assert_equal("A1:XFE1048577", Xlsxrb.range_to_ref(0, 0, 1_048_576, 16_384)) }
    assert_deprecated(outside.call("A1048577:B1", "range_to_ref")) { assert_equal("A1048577:B1", Xlsxrb.range_to_ref([[1_048_576, 0], [0, 1]])) }
    assert_deprecated(outside.call("XFE1", "range_to_ref")) { assert_equal("XFE1", Xlsxrb.range_to_ref(0, 16_384)) }

    # The last cell of a worksheet is inside it.
    quiet = capture_warnings do
      assert_equal([1_048_575, 16_383], Xlsxrb.parse_ref("XFD1048576"))
      assert_equal([[0, 0], [1_048_575, 16_383]], Xlsxrb.parse_range("A1:XFD1048576"))
      assert_equal("XFD1048576", Xlsxrb.cell_to_ref(1_048_575, 16_383))
      assert_equal("XFD", Xlsxrb.column_letter(16_383))
      assert_equal("A1:XFD1048576", Xlsxrb.range_to_ref([[0, 0], [1_048_575, 16_383]]))
      # Asking a sheet for what it holds outside its cells is not a conversion, and finds nothing.
      bytes = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } })
      sheet = Xlsxrb.load(StringIO.new(bytes)).sheets[0]
      Xlsxrb.read(StringIO.new(bytes)) { |streamed| assert_equal([nil, nil], [streamed, sheet].map { |held| held.hyperlink(0, 16_384) }) }
    end
    assert_equal("", quiet)
  end

  test "top-level Xlsxrb coordinate and date facade" do
    assert_equal(16_384, Xlsxrb::MAX_COLUMN)
    assert_equal([0, 0], Xlsxrb.parse_ref("A1"))
    assert_equal([9, 2], Xlsxrb.parse_ref("C10"))
    assert_equal("A1", Xlsxrb.cell_to_ref(0, 0))
    assert_equal("C10", Xlsxrb.cell_to_ref(9, 2))
    assert_equal(0, Xlsxrb.column_index("A"))
    assert_equal(26, Xlsxrb.column_index("AA"))
    assert_equal("A", Xlsxrb.column_letter(0))
    assert_equal("AA", Xlsxrb.column_letter(26))
    assert_equal([[0, 0], [9, 2]], Xlsxrb.parse_range("A1:C10"))
    assert_equal("A1:C10", Xlsxrb.range_to_ref(0, 0, 9, 2))
    assert_equal("A1:C10", Xlsxrb.range_to_ref([[0, 0], [9, 2]]))
    assert_equal("A1", Xlsxrb.range_to_ref(0, 0, 0, 0))
    assert_equal("A1", Xlsxrb.range_to_ref([[0, 0], [0, 0]]))

    assert_equal("100.00", Xlsxrb.format_value(100, "0.00"))
    t = Time.utc(2026, 1, 1, 12, 0, 0)
    serial = Xlsxrb.time_to_serial(t)
    assert_in_delta(46_023.5, serial, 0.0001)
    assert_equal(t, Xlsxrb.serial_to_time(serial))

    # Formula helpers
    sf = Xlsxrb.shared_formula("A1*2", shared_index: 1, ref: "B1:B10")
    assert_equal(:shared, sf.type)
    assert_equal(1, sf.shared_index)

    af1 = Xlsxrb.array_formula("SUM(A1:A10)", ref: "B1")
    assert_equal(:array, af1.type)
    assert_equal("B1", af1.ref)

    af2 = Xlsxrb.array_formula("SUM(A1:A10)", ref: "B1", cached_value: Xlsxrb::Elements::CellError::VALUE)
    assert_equal(:array, af2.type)
    assert_equal("B1", af2.ref)
    assert_equal("#VALUE!", af2.cached_value.to_s)
  end

  test "Elements::CellError constants" do
    assert_equal("#NULL!", Xlsxrb::Elements::CellError::NULL.code)
    assert_equal("#DIV/0!", Xlsxrb::Elements::CellError::DIV0.code)
    assert_equal("#VALUE!", Xlsxrb::Elements::CellError::VALUE.code)
    assert_equal("#REF!", Xlsxrb::Elements::CellError::REF.code)
    assert_equal("#NAME?", Xlsxrb::Elements::CellError::NAME.code)
    assert_equal("#NUM!", Xlsxrb::Elements::CellError::NUM.code)
    assert_equal("#N/A", Xlsxrb::Elements::CellError::NA.code)
    assert_equal("#GETTING_DATA", Xlsxrb::Elements::CellError::GETTING_DATA.code)
  end

  test "write defaults to Agile encryption and rejects unsupported or passwordless encryption_mode" do
    workbook = Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }
    writers = {
      "streamed" => ->(**options) { Xlsxrb.write(**options) { |w| w.sheet("S") { |s| s.row([1]) } } },
      "built" => ->(**options) { Xlsxrb.write(workbook, **options) }
    }
    # The version of the EncryptionInfo stream: 3.2 is Standard and 4.4 is Agile.
    version = ->(data) { Xlsxrb::Ooxml::Cfb::Reader.new(data).read_stream("EncryptionInfo")[0, 4].unpack("vv") }

    writers.each do |label, writer|
      data = nil
      assert_equal("", capture_stderr { data = writer.call(password: "secret") }, label)
      assert_equal([4, 4], version.call(data), label)
      assert_equal("", capture_stderr { data = writer.call(password: "secret", encryption_mode: :agile) }, label)
      assert_equal([4, 4], version.call(data), label)

      %i[standard bogus].each do |bad_mode|
        assert_raise(ArgumentError, "#{label}: #{bad_mode.inspect}") { writer.call(password: "secret", encryption_mode: bad_mode) }
      end
      assert_raise(ArgumentError, "#{label}: string mode") { writer.call(password: "secret", encryption_mode: "agile") } unless defined?(RBS::Test)
      assert_raise(ArgumentError, "#{label}: without password") { writer.call(encryption_mode: :agile) }
    end

    Dir.mktmpdir do |dir|
      target = File.join(dir, "untouched.xlsx")
      assert_raise(ArgumentError) { Xlsxrb.write(target, encryption_mode: :agile) { |w| w.sheet("S") { |s| s.row([1]) } } }
      assert_false(File.exist?(target))
      File.binwrite(target, "ORIGINAL")
      assert_raise(ArgumentError) { Xlsxrb.write(target, workbook, encryption_mode: :agile) }
      assert_equal("ORIGINAL", File.binread(target))
    end
  end

  test "a String given to load and read is a file path, and xlsx data in it is rejected" do
    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S") { |s| s.row([1]) } }
    data = io.string
    encrypted_io = StringIO.new
    Xlsxrb.write(encrypted_io, password: "secret") { |w| w.sheet("S") { |s| s.row([1]) } }
    message = "A String given to Xlsxrb.load and Xlsxrb.read is a file path, and this one holds xlsx data; pass the data as a stream, as in StringIO.new(data)."

    readers = {
      "load" => ->(source, **options) { Xlsxrb.load(source, **options).sheets.map(&:name) },
      "read" => lambda do |source, **options|
        names = []
        Xlsxrb.read(source, **options) { |sheet| names << sheet.name }
        names
      end
    }
    readers.each do |label, reader|
      err = capture_stderr do
        error = assert_raise(ArgumentError, label) { reader.call(data) }
        assert_equal(message, error.message, label)
        error = assert_raise(ArgumentError, "#{label}: encrypted") { reader.call(encrypted_io.string, password: "secret") }
        assert_equal(message, error.message, label)
        # Text that names no file is a missing file, whatever it starts with.
        assert_raise(Errno::ENOENT, label) { reader.call("PK\x03\x04 is not a file") }

        assert_equal(["S"], reader.call(StringIO.new(data)), label)
        assert_equal(["S"], reader.call(StringIO.new(encrypted_io.string), password: "secret"), label)
        Tempfile.create(["book", ".xlsx"]) do |file|
          file.binmode
          file.write(data)
          file.close
          assert_equal(["S"], reader.call(file.path), label)
          assert_equal(["S"], reader.call(Pathname.new(file.path)), label)
        end
      end
      assert_equal("", err, label)
    end
  end

  test "an encrypted workbook given as a stream reports a wrong password" do
    io = StringIO.new
    Xlsxrb.write(io, password: "right") { |w| w.sheet("S") { |s| s.row([1]) } }

    assert_equal(["S"], Xlsxrb.load(StringIO.new(io.string), password: "right").sheets.map(&:name))
    assert_raise(Xlsxrb::InvalidPasswordError) { Xlsxrb.load(StringIO.new(io.string), password: "wrong") }
    assert_raise(Xlsxrb::InvalidPasswordError) { Xlsxrb.read(StringIO.new(io.string), password: "wrong") { |sheet| sheet.each_row.to_a } }
  end

  test "cell_styles and row_style in WorksheetBuilder#row" do
    builder = Xlsxrb::WorksheetBuilder.new("Sheet1")
    builder.style(:b, bold: true)
    builder.style(:r, font_color: "FF0000")

    # Canonical cell_styles and row_style
    builder.row([1, 2], cell_styles: [:b, nil], row_style: :r)
    row = builder.__send__(:build).rows.last
    assert_equal(:r, row.style_index)
    assert_equal(:b, row.cells[0].unresolved_style)
  end

  test "build is private on WorkbookBuilder and WorksheetBuilder" do
    workbook_builder = Xlsxrb::WorkbookBuilder.new
    sheet_builder = nil
    workbook_builder.sheet("S") do |s|
      sheet_builder = s
      s.row([1])
    end

    assert_raise(NoMethodError) { workbook_builder.build }
    assert_raise(NoMethodError) { sheet_builder.build }
    assert_false(workbook_builder.respond_to?(:build))
    assert_false(sheet_builder.respond_to?(:build))
    assert_equal("", capture_stderr { assert_equal(1, Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } }.sheets.size) })
  end

  test "sheet returns the writer of the new sheet, the one that [] returns, in both modes" do
    Xlsxrb.build do |w|
      yielded = nil
      returned = w.sheet("S") { |s| yielded = s }
      assert_instance_of(Xlsxrb::WorksheetBuilder, returned)
      assert_same(yielded, returned)
      assert_same(returned, w["S"])
      assert_same(returned, w[0])
      assert_same(returned, w[])
      assert_same(w.sheet("T"), w[])
      assert_same(returned, w[:S])
    end

    Xlsxrb.write(StringIO.new) do |w|
      yielded = nil
      returned = w.sheet("S") { |s| yielded = s }
      assert_instance_of(Xlsxrb::StreamWriter::WorksheetProxy, returned)
      assert_same(yielded, returned)
      assert_same(returned, w["S"])
      assert_same(returned, w[0])
      assert_same(returned, w[])
      assert_equal("S", returned.name)
      assert_same(w.sheet("T"), w[])
      assert_same(returned, w[:S])
    end
  end

  test "a sheet is written through what sheet and [] return, in both modes" do
    author = lambda do |w|
      first = w.sheet("First")
      first.row(["a"])
      w["First"].row(["b"])
      w[0] << ["c"]
      w[] { |s| s.row(["d"]) }
      w.sheet("Second") { |s| s.row([1]) }
      w[].row([2])
    end
    expected = { "First" => [["a"], ["b"], ["c"], ["d"]], "Second" => [[1], [2]] }

    built = Xlsxrb.build(&author)
    assert_equal(expected, built.sheets.to_h { |sheet| [sheet.name, sheet.rows.map(&:values)] })

    io = StringIO.new
    assert_equal("", capture_stderr { Xlsxrb.write(io, &author) })
    streamed = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(expected, streamed.sheets.to_h { |sheet| [sheet.name, sheet.rows.map(&:values)] })
  end

  test "WorkbookBuilder writes any sheet in any order until the build ends" do
    workbook = Xlsxrb.build do |w|
      summary = w.sheet("Summary") { |s| s.row(%w[Sheet Rows]) }
      w.style(:total, bold: true)
      w.sheet("Data") do |s|
        s.row([1])
        s.row([2])
      end
      summary.row(["Data", 2], cell_styles: :total)
      w["Summary"].defined_name("SummaryTotal", range: "B2")
      w[0].freeze_pane(row: 1)
      w["Data"].tab_color = "FF0000"
    end

    summary = workbook.sheet("Summary")
    assert_equal([%w[Sheet Rows], ["Data", 2]], summary.rows.map(&:values))
    assert_true(workbook.styles.fonts[workbook.styles.cell_format(summary["B2"].style_index).font_id].bold?)
    assert_equal(1, summary.freeze_pane.row)
    assert_equal(["SummaryTotal"], workbook.defined_names.map(&:name))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), workbook.sheet("Data").tab_color)
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
    assert_equal([%w[Sheet Rows], ["Data", 2]], loaded.sheet("Summary").rows.map(&:values))
    assert_equal([[1], [2]], loaded.sheet("Data").rows.map(&:values))
  end

  test "WorkbookBuilder#[] looks a sheet up and never adds one after the first" do
    workbook = Xlsxrb.build do |w|
      assert_equal([], w.sheet_names)
      w[] { |s| s.row([1]) }
      assert_equal(["Sheet1"], w.sheet_names)
      w[] { |s| s.row([2]) }
      assert_equal(["Sheet1"], w.sheet_names)

      assert_equal("Sheet 'A' does not exist. Create it with sheet.", assert_raise(ArgumentError) { w["A"] }.message)
      assert_equal("Sheet 'sheet1' does not exist. Create it with sheet.", assert_raise(ArgumentError) { w["sheet1"] }.message)
      assert_equal("Sheet index 1 out of bounds", assert_raise(ArgumentError) { w[1] }.message)
      assert_raise(ArgumentError) { w["A"] { |s| s.row([3]) } }
      assert_equal(["Sheet1"], w.sheet_names)
    end

    assert_equal(["Sheet1"], workbook.sheets.map(&:name))
    assert_equal([[1], [2]], workbook.sheets[0].rows.map(&:values))
    assert_false(Xlsxrb.const_defined?(:DeferredWorksheet))
  end

  test "style returns nil on builders, stream writers, and their sheets" do
    returned = {}
    err = capture_stderr do
      Xlsxrb.write(StringIO.new) do |w|
        returned[:stream] = w.style("s", bold: true)
        returned[:stream_block] = w.style("u") { |b| b.italic = true }
        w.sheet("S") { |s| returned[:stream_sheet] = s.style("t", italic: true) }
      end
      Xlsxrb.build do |w|
        returned[:build] = w.style("b", bold: true)
        returned[:build_block] = w.style("u") { |b| b.italic = true }
        w.sheet("S") { |s| returned[:build_sheet] = s.style("c", italic: true) }
      end
    end
    assert_equal("", err)
    assert_equal(%i[stream stream_block stream_sheet build build_block build_sheet], returned.keys)
    returned.each { |label, value| assert_nil(value, label.to_s) }
    assert_false(Xlsxrb.const_defined?(:ReturnedStyleBuilder))

    # A style is configured with options or in the block.
    wb = Xlsxrb.build do |w|
      w.style("b", bold: true) { |b| b.italic = true }
      w.sheet("S") { |s| s.row([1], cell_styles: "b") }
    end
    loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb)))
    font = loaded.styles.fonts[loaded.styles.cell_format(loaded.sheets.first.rows.first.cells.first.style_index).font_id]
    assert_true(font.bold? && font.italic?)
  end

  test "StreamWriter#[] raises for a sheet that does not exist, as WorkbookBuilder#[] does" do
    messages = []
    names = nil
    err = capture_stderr do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("A") { |s| s.row([1]) }
        w["A"]
        w[0]
        w[]
        messages << assert_raise(ArgumentError) { w["B"] }.message
        messages << assert_raise(ArgumentError) { w["a"] }.message
        messages << assert_raise(ArgumentError) { w[1] }.message
        assert_raise(ArgumentError) { w["B"] { |s| s.row([1]) } }
        w.sheet("C")
        messages << assert_raise(Xlsxrb::Error) { w["A"].row([2]) }.message
        names = w.sheet_names
      end
    end

    assert_equal("", err)
    assert_equal(%w[A C], names)
    assert_equal(["Sheet 'B' does not exist. Create it with sheet.",
                  "Sheet 'a' does not exist. Create it with sheet.",
                  "Sheet index 1 out of bounds",
                  "Sheet 'A' is no longer active. In streaming mode, you cannot write to a previous sheet."], messages)

    build_messages = []
    Xlsxrb.build do |w|
      w.sheet("A")
      build_messages << assert_raise(ArgumentError) { w["B"] }.message
      build_messages << assert_raise(ArgumentError) { w["a"] }.message
      build_messages << assert_raise(ArgumentError) { w[1] }.message
    end
    assert_equal(messages.first(3), build_messages)
  end

  test "style options and the Xlsxrb::Colors helpers emit no deprecation warning" do
    clean = capture_stderr do
      Xlsxrb.build do |b|
        b.style("h", bold: true)
        b.sheet("S") { |s| s.row([1], cell_styles: ["h"]) }
      end
      assert_equal("0000FF", Xlsxrb::Colors.palette_color(12))
      assert_equal("000080", Xlsxrb::Colors.to_hex(:navy))
    end
    assert_equal("", clean)
  end

  test "the totals_row: option of table is rejected in both modes" do
    table = ->(s) { s.table("A1:B3", columns: %w[A B], totals_row: true) }
    error = assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S", &table) } }
    assert_include(error.message, "unknown keyword: :totals_row for table")
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S", &table) } }
    assert_raise(ArgumentError) { Xlsxrb::TableBuilder.new("A1:B3", columns: %w[A B], totals_row: true) }
  end

  test "sheet-level methods are on the sheet that StreamWriter#sheet returns and not on the StreamWriter" do
    png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*").freeze

    sheet_calls = [
      [:state, :state.to_proc],
      [:state=, ->(w) { w.state = :visible }],
      [:tab_color, :tab_color.to_proc],
      [:tab_color=, ->(w) { w.tab_color = "FF0000" }],
      [:sheet_properties, ->(w) { w.sheet_properties(filter_mode: false) }],
      [:sheet_properties=, ->(w) { w.sheet_properties = { filter_mode: false } }],
      [:sheet_view, ->(w) { w.sheet_view(show_grid_lines: true) }],
      [:sheet_view=, ->(w) { w.sheet_view = { show_grid_lines: true } }],
      [:sheet_format, ->(w) { w.sheet_format(default_row_height: 18) }],
      [:sheet_format=, ->(w) { w.sheet_format = { default_row_height: 18 } }],
      [:outline_properties, ->(w) { w.outline_properties(summary_below: true) }],
      [:outline_properties=, ->(w) { w.outline_properties = { summary_below: true } }],
      [:freeze_pane, ->(w) { w.freeze_pane(row: 1) }],
      [:freeze_pane=, ->(w) { w.freeze_pane = nil }],
      [:split_pane, ->(w) { w.split_pane(x_split: 100) }],
      [:split_pane=, ->(w) { w.split_pane = nil }],
      [:selection, ->(w) { w.selection("A1") }],
      [:selection=, ->(w) { w.selection = { active_cell: "A1" } }],
      [:fit_to_page?, :fit_to_page?.to_proc],
      [:fit_to_page=, ->(w) { w.fit_to_page = false }],
      [:column, ->(w) { w.column(0, width: 15) }],
      [:columns, :columns.to_proc],
      [:group_columns, ->(w) { w.group_columns(1..2, outline_level: 1) }],
      [:row, ->(w) { w.row(%w[A B]) }],
      [:<<, ->(w) { w << [1, 2] }],
      [:skip_rows, ->(w) { w.skip_rows(1) }],
      [:group_rows, ->(w) { w.group_rows(outline_level: 1) { |_wr| nil } }],
      [:merge, ->(w) { w.merge("A1:B1") }],
      [:hyperlink, ->(w) { w.hyperlink("A1", "https://example.com") }],
      [:auto_filter, :auto_filter.to_proc],
      [:auto_filter=, ->(w) { w.auto_filter = "A1:B2" }],
      [:filter_column, ->(w) { (w.auto_filter = "A1:B2") && w.filter_column(0, ["A"]) }],
      [:sort_state, ->(w) { w.sort_state("A1:B2", [{ ref: "A2:A2" }]) }],
      [:sort_state=, ->(w) { w.sort_state = nil }],
      [:data_validation, ->(w) { w.data_validation("A2:A5", type: :list, list: %w[X Y]) }],
      [:conditional_format, ->(w) { w.conditional_format("A2:A5", type: :cell_is, operator: :greater_than, formulas: "0", fill_color: "FFEEAA") }],
      [:table, ->(w) { 2.times { w.row(%w[A B]) } && w.table("A1:B2", columns: %w[A B]) }],
      [:pivot_table, ->(w) { w.pivot_table("Data!A1:B2", field_names: %w[a b], row_fields: [0], data_fields: [{ field: 1 }]) }],
      [:comment, ->(w) { w.comment("A1", "Note") }],
      [:threaded_comment, ->(w) { w.threaded_comment("B1", "Thread") }],
      [:sparkline_group, ->(w) { w.sparkline_group(sparklines: [{ formula: "Data!A2:B2", sqref: "C2" }]) }],
      [:chart, ->(w) { w.chart(:column) { |c| c.series(values: "Data!$B$2:$B$2") } }],
      [:image, ->(w) { w.image(png) }],
      [:background_image, :background_image.to_proc],
      [:background_image=, ->(w) { w.background_image = { data: png, extension: "png" } }],
      [:header_footer_image, ->(w) { w.header_footer_image(png, position: :left_header, extension: "png") }],
      [:shape, ->(w) { w.shape(preset: :rect) }],
      [:page_margins, ->(w) { w.page_margins(left: 0.75) }],
      [:page_margins=, ->(w) { w.page_margins = { left: 0.75 } }],
      [:page_setup, ->(w) { w.page_setup(orientation: :landscape) }],
      [:page_setup=, ->(w) { w.page_setup = { orientation: :portrait } }],
      [:header_footer, ->(w) { w.header_footer(odd_header: "&CHdr") }],
      [:header_footer=, ->(w) { w.header_footer = { odd_header: "&CFtr" } }],
      [:print_options, ->(w) { w.print_options(grid_lines: true) }],
      [:print_options=, ->(w) { w.print_options = { grid_lines: false } }],
      [:sheet_protection, ->(w) { w.sheet_protection(sheet: true) }],
      [:sheet_protection=, ->(w) { w.sheet_protection = false }],
      [:row_break, ->(w) { w.row_break(0) }],
      [:column_break, ->(w) { w.column_break(0) }],
      [:protected_range, ->(w) { w.protected_range("R", "A1:B2") }],
      [:cell_watch, ->(w) { w.cell_watch("A1") }],
      [:ignored_error, ->(w) { w.ignored_error("A1", evaluation_error: true) }],
      [:ignored_errors, :ignored_errors.to_proc],
      [:phonetic_properties, :phonetic_properties.to_proc],
      [:phonetic_properties=, ->(w) { w.phonetic_properties = { font_id: 0 } }],
      [:sheet_calculation_properties, :sheet_calculation_properties.to_proc],
      [:sheet_calculation_properties=, ->(w) { w.sheet_calculation_properties = { full_calculation_on_load: true } }]
    ]

    assert_equal(67, sheet_calls.size)
    sheet_calls.each do |name, fn|
      err = capture_stderr do
        Xlsxrb.write(StringIO.new) do |w|
          sheet = w.sheet("Data")
          refute_respond_to(w, name, "StreamWriter##{name} is removed")
          assert_raise(NoMethodError) { fn.call(w) }
          assert_respond_to(sheet, name)
          fn.call(sheet)
        end
      end
      assert_equal("", err, "Expected no warning from #{name} on the sheet")
    end

    # A sheet that is looked up takes the same calls, and so does the sheet a group_rows block yields.
    clean_err = capture_stderr do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("Clean") do |s|
          s.state = :visible
          s.tab_color = "112233"
          s.sheet_properties(filter_mode: false)
          s.sheet_view(show_grid_lines: true)
          s.sheet_format(default_row_height: 18)
          s.outline_properties(summary_below: true)
          s.outline_properties = { summary_below: false }
          s.column(0, width: 12)
          s.group_columns(1..2, outline_level: 1)
          s.row(%w[A B])
          s << [1, 2]
          s.group_rows(outline_level: 1) { |sub| sub.row([3, 4]) }
          s.merge("A1:B1")
          s.auto_filter = "A1:B2"
          assert_equal("A1:B2", s.auto_filter)
          assert_equal(:visible, s.state)
          s.ignored_error("A1", evaluation_error: true)
          assert_equal(1, s.ignored_errors.size)
        end
      end
    end
    assert_equal("", clean_err)

    Xlsxrb.write(StringIO.new) do |w|
      sheet = w.sheet("TabColorReturn")
      assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), sheet.send(:tab_color=, "FF0000"))
      assert_nil(sheet.send(:tab_color=, nil))
    end
  end

  test "outline_properties 0-arg getter returns an Elements::OutlineProperties in both modes" do
    Xlsxrb.build do |wb|
      wb.sheet("Outlines") do |s|
        assert_equal(Xlsxrb::Elements::OutlineProperties.new, s.outline_properties)
        assert_equal([true, true, true, false], [s.outline_properties.summary_below?, s.outline_properties.summary_right?, s.outline_properties.show_outline_symbols?, s.outline_properties.apply_styles?])
        s.outline_properties(summary_below: false, summary_right: false, show_outline_symbols: false, apply_styles: true)
        outline = s.outline_properties
        assert_equal(
          Xlsxrb::Elements::OutlineProperties.new(summary_below: false, summary_right: false, show_outline_symbols: false, apply_styles: true),
          outline
        )
        assert_equal([false, false, false, true], [outline.summary_below?, outline.summary_right?, outline.show_outline_symbols?, outline.apply_styles?])
        assert_equal({ apply_styles: true, summary_below: false, summary_right: false, show_outline_symbols: false }, outline.to_h)

        wb.sheet("Copy") do |copy|
          copy.outline_properties = outline
          assert_equal(outline, copy.outline_properties)
        end
      end
    end

    Xlsxrb.write(StringIO.new) do |wb|
      wb.sheet("Outlines") do |s|
        assert_equal(Xlsxrb::Elements::OutlineProperties.new, s.outline_properties)
        s.outline_properties(summary_below: false, summary_right: false, show_outline_symbols: false, apply_styles: true)
        outline = s.outline_properties
        assert_equal(
          Xlsxrb::Elements::OutlineProperties.new(summary_below: false, summary_right: false, show_outline_symbols: false, apply_styles: true),
          outline
        )
        assert_equal([false, false, false, true], [outline.summary_below?, outline.summary_right?, outline.show_outline_symbols?, outline.apply_styles?])
        assert_equal({ apply_styles: true, summary_below: false, summary_right: false, show_outline_symbols: false }, outline.to_h)
      end
    end
  end

  test "outline_properties is the same Elements::OutlineProperties while a sheet is written and after it is read, in every mode" do
    [
      {},
      { summary_below: false },
      { apply_styles: true },
      { summary_below: true, summary_right: true, show_outline_symbols: true, apply_styles: false },
      { summary_below: false, summary_right: false, show_outline_symbols: false, apply_styles: true }
    ].each do |settings|
      expected = Xlsxrb::Elements::OutlineProperties.new(**settings)
      define = lambda do |seen|
        lambda do |w|
          w.sheet("S") do |s|
            s.outline_properties(**settings) unless settings.empty?
            seen << s.outline_properties
            s.row([1])
          end
        end
      end

      seen = []
      built = Xlsxrb.build(&define.call(seen))
      built_io = StringIO.new
      Xlsxrb.write(built_io, built)
      streamed_io = StringIO.new
      Xlsxrb.write(streamed_io, &define.call(seen))
      seen << built.sheet(0).outline_properties
      [built_io, streamed_io].each do |io|
        seen << Xlsxrb.load(StringIO.new(io.string)).sheet(0).outline_properties
        Xlsxrb.read(StringIO.new(io.string)) { |sheet| seen << sheet.outline_properties }
      end

      assert_equal([expected] * 7, seen, settings.inspect)
      assert_true(seen.all?(&:frozen?), settings.inspect)
    end
  end

  test "StreamWriter raises for sheet settings that come after rows of the sheet" do
    settings = {
      "column" => ->(s) { s.column(0, width: 10) },
      "freeze_pane" => ->(s) { s.freeze_pane(row: 1, column: 0) },
      "freeze_pane=" => ->(s) { s.freeze_pane = { row: 1, column: 0 } },
      "split_pane" => ->(s) { s.split_pane(x_split: 100) },
      "split_pane=" => ->(s) { s.split_pane = { x_split: 100 } },
      "selection" => ->(s) { s.selection("B2") },
      "selection=" => ->(s) { s.selection = { active_cell: "B2" } },
      "sheet_view" => ->(s) { s.sheet_view(show_grid_lines: false) },
      "sheet_view=" => ->(s) { s.sheet_view = { show_grid_lines: false } },
      "sheet_format" => ->(s) { s.sheet_format(default_row_height: 20) },
      "sheet_format=" => ->(s) { s.sheet_format = { default_row_height: 20 } },
      "sheet_properties" => ->(s) { s.sheet_properties(fit_to_page: true) },
      "sheet_properties=" => ->(s) { s.sheet_properties = { fit_to_page: true } },
      "tab_color=" => ->(s) { s.tab_color = "FF0000" },
      "code_name=" => ->(s) { s.code_name = "Sheet1Code" },
      "fit_to_page=" => ->(s) { s.fit_to_page = true },
      "outline_properties" => ->(s) { s.outline_properties(summary_below: false) },
      "page_setup with fit_to_width or fit_to_height" => ->(s) { s.page_setup(fit_to_width: 1) }
    }

    settings.each do |name, set|
      before = capture_stderr do
        Xlsxrb.write(StringIO.new) do |w|
          w.sheet("S") do |s|
            set.call(s) && nil
            s.row([1])
          end
        end
      end
      assert_equal("", before, "#{name} before rows")

      io = StringIO.new
      error = nil
      after = capture_stderr do
        Xlsxrb.write(io) do |w|
          w.sheet("S") do |s|
            s.row([1])
            error = assert_raise(Xlsxrb::Error, name) { set.call(s) }
            s.row([2])
          end
        end
      end
      assert_equal("", after, name)
      assert_equal("#{name} cannot be called after rows of sheet 'S' are written: StreamWriter writes this setting " \
                   "at the start of the sheet. Call it before the first row.", error.message)
      # The rejected setting leaves the sheet as it was, and the rows around it are written.
      sheet = Xlsxrb.load(StringIO.new(io.string)).sheet("S")
      assert_equal([[1], [2]], sheet.rows.map(&:values), name)
      assert_equal([], sheet.columns, name)
      assert_nil(sheet.freeze_pane, name)
      assert_nil(sheet.split_pane, name)
      assert_nil(sheet.tab_color, name)
      assert_nil(sheet.code_name, name)
      assert_false(sheet.fit_to_page?, name)
    end

    # A skipped row counts as a row, and the same settings build in any order.
    assert_raise(Xlsxrb::Error) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          s.skip_rows
          s.freeze_pane(row: 1)
        end
      end
    end
    settings.each_value do |set|
      Xlsxrb.build do |w|
        w.sheet("S") do |s|
          s.row([1])
          set.call(s)
        end
      end
    end

    quiet = capture_stderr do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") do |s|
          s.row([1])
          s.freeze_pane
          s.sheet_view
          s.outline_properties
          s.page_setup(orientation: :landscape)
        end
        w.sheet("T") { |s| s.tab_color = "00FF00" }
      end
    end
    assert_equal("", quiet, "reading settings, page setup without fitting, and a new sheet neither raise nor warn")
  end

  test "using a sheet only through the workbook does not warn" do
    assert_equal("", capture_stderr { Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } } })
  end

  test "a sheet builder accepts rows after its sheet block and rejects them after the build" do
    leaked = nil
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        leaked = s
        s.row([1])
      end
      leaked.row([2])
      leaked << [3]
      leaked.skip_rows
      leaked.group_rows(0..0)
    end

    message = "The workbook is built: configure sheet 'S' and add its rows inside the block given to Xlsxrb.build"
    assert_equal(message, assert_raise(Xlsxrb::Error) { leaked.row([4]) }.message)
    assert_raise(Xlsxrb::Error) { leaked << [4] }
    assert_raise(Xlsxrb::Error) { leaked.skip_rows }
    assert_raise(Xlsxrb::Error) { leaked.group_rows(0..0) }
    assert_equal([[1], [2], [3]], workbook.sheets[0].rows.map(&:values))
    assert_equal(1, workbook.sheets[0].rows[0].outline_level)
  end

  test "cell_styles and row_style in StreamWriter#row and WorksheetProxy#row" do
    io = StringIO.new
    writer = Xlsxrb::StreamWriter.new(io)
    writer.style(:b, bold: true)
    writer.style(:r, font_color: "FF0000")

    # Proxy with cell_styles and row_style
    writer.sheet("S1") do |proxy|
      proxy.row([1, 2], cell_styles: [:b, nil], row_style: :r)
    end

    writer.close
  end

  test "Elements::Cell.new style vs style_index" do
    # Cell.new with style:
    c1 = without_warnings { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, style: :bold) }
    assert_equal(:bold, c1.unresolved_style)
    assert_nil(c1.style_index)

    # Cell.new with style_index Integer
    c2 = Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 42, style_index: 5)
    assert_nil(c2.unresolved_style)
    assert_equal(5, c2.style_index)
  end

  test "singular builders" do
    wb = Xlsxrb.build do |b|
      b.workbook_protection(lock_structure: true)
      b.sheet("S1") do |s|
        s.data_validation("A1:A10") { |v| v.list = %w[X Y] }
        s.sheet_protection(sheet: true)
        s.selection("B2:C5")
        s.sheet_properties(tab_color: "FF0000", enable_format_conditions_calculation: true)
        s.print_options(grid_lines: true)
        s.sheet_view(show_grid_lines: false)
      end
    end
    ws = wb.sheet(0)
    assert_true(wb.workbook_protection.lock_structure?)
    assert_equal(1, ws.data_validations.size)
    assert_true(ws.sheet_protection.sheet?)
    assert_equal "B2:C5", ws.selections.first.sqref
    assert_equal Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), ws.sheet_properties.tab_color
    assert ws.sheet_properties.enable_format_conditions_calculation?
    assert ws.print_options.grid_lines?
    assert_false ws.sheet_view.show_grid_lines?
  end

  test "page breaks, column spelling, and image accessors" do
    wb = Xlsxrb.build do |b|
      b.sheet("S1") do |s|
        s.row_break(5)
        s.column_break(:C)
      end
    end
    ws = wb.sheet(0)
    assert_equal([{ id: 5, max: 16_383, manual: true }], ws.row_breaks.map(&:to_h))
    assert_equal([{ id: 2, max: 1_048_575, manual: true }], ws.column_breaks.map(&:to_h))

    # Elements::Image from_column / to_column
    img = Xlsxrb::Elements::Image.new(filename: "test.png", from_column: 1, to_column: 3)
    assert_equal 1, img.from_column
    assert_equal 3, img.to_column
  end

  test "filter_column coercion, defined_name scope, and DataValidationBuilder#list" do
    wb = Xlsxrb.build do |b|
      b.defined_name("GlobalRate", "0.15", scope: :workbook)
      b.sheet("S1") do |s|
        s.auto_filter = "A1:D10"
        s.filter_column("B", %w[Active Pending])
        s.filter_column(:C, ["High"])
        s.defined_name("LocalRef", columns: "B", rows: 2, scope: "S1")
      end
    end
    ws = wb.sheet(0)
    fc = ws.filter_columns
    assert fc.key?(1)
    assert fc.key?(2)

    # DataValidationBuilder#list and #list=
    builder = Xlsxrb::DataValidationBuilder.new("A1")
    assert_false(builder.respond_to?(:[]))
    assert_false(builder.respond_to?(:[]=))
    builder.list = %w[One Two Three]
    assert_equal %w[One Two Three], builder.list
    res = builder.to_h
    assert_equal %w[One Two Three], res[:list]
    assert_nil res[:in]
  end

  test "ChartBuilder and SeriesBuilder zero-arg readers and attr= writers" do
    cb = Xlsxrb::ChartBuilder.new
    cb.title = "Sales Report"
    assert_equal "Sales Report", cb.title
    assert_equal "Sales Report", cb.title

    cb.type = :bar
    assert_equal :bar, cb.type
    assert_equal :bar, cb.type

    cb.legend(position: :bottom)
    assert_equal({ position: :bottom }, cb.legend)

    sb = Xlsxrb::ChartBuilder::SeriesBuilder.new
    sb.name = "Revenue"
    assert_equal "Revenue", sb.name
    assert_equal "Revenue", sb.name

    sb.values = "Sheet1!B2:B10"
    assert_equal "Sheet1!B2:B10", sb.values
    assert_equal "Sheet1!B2:B10", sb.values

    sb.categories = "Sheet1!A2:A10"
    assert_equal "Sheet1!A2:A10", sb.categories
    assert_equal "Sheet1!A2:A10", sb.categories
  end

  test "StyleBuilder font_size, alignment, protection, and attr= writers" do
    sb = Xlsxrb::StyleBuilder.new("CustomStyle")
    sb.bold = true
    sb.italic = true
    sb.font_name = "Calibri"
    sb.font_size = 14
    sb.font_color = :red
    sb.underline = :double
    sb.strike = true

    assert_equal 14, sb.font_size
    assert_equal 14, sb.font_size

    sb.align_horizontal = :center
    sb.align_vertical = :top
    sb.wrap_text = true
    sb.text_rotation = 45
    sb.indent = 2
    assert_equal(Xlsxrb::Elements::Alignment.new(horizontal: :center, vertical: :top, wrap_text: true, text_rotation: 45, indent: 2), sb.alignment)

    # Fluent alignment kwargs
    sb.alignment(horizontal: :right)
    assert_equal(:right, sb.alignment.horizontal)

    # Protection
    sb.locked = true
    sb.hidden = false
    assert_equal(Xlsxrb::Elements::CellProtection.new(locked: true, hidden: false), sb.protection)

    # Number format
    sb.number_format = "#,##0.00"
    assert_equal "#,##0.00", sb.number_format
  end

  test "ConditionalFormatBuilder dxf_id, font_size, and deprecations" do
    cf = Xlsxrb::ConditionalFormatBuilder.new("A1:A10")
    assert_false(cf.respond_to?(:[]))
    assert_false(cf.respond_to?(:[]=))

    cf.differential_format_id = 3
    assert_equal 3, cf.differential_format_id
    assert_nil cf.to_h[:format_id]

    cf.font_size = 12
    assert_equal 12, cf.font_size
    assert_equal 12, cf.font_size
    assert_nil cf.to_h[:size]
  end

  test "WorkbookBuilder#style, StreamWriter#[], and DSL return types" do
    builder_styles = nil
    wb = Xlsxrb.build do |b|
      b.style(:headline, bold: true, font_size: 16)
      builder_styles = b.styles
      b.sheet("Main") do |s|
        s.auto_filter = "A1:C10"
        assert_equal "A1:C10", s.auto_filter
        ret_fc = s.filter_column("A", ["Val"])
        assert_nil ret_fc
        ret_sort = s.sort_state("A1:C10", [{ ref: "A1:A10" }])
        assert_nil ret_sort
        ret_outline = s.outline_properties(summary_below: true)
        assert_nil ret_outline
        ret_split = s.split_pane(x_split: 100, y_split: 200)
        assert_nil ret_split
        ret_com = s.comment("A1", "Test comment")
        assert_nil ret_com
        ret_tc = s.threaded_comment("B2", "Threaded comment")
        assert_nil ret_tc
      end
    end
    assert(builder_styles.key?("headline") || builder_styles.key?(:headline))
    assert_not_nil wb.sheet(0)

    # StreamWriter#[]
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("First") do |s|
        s.row([1, 2, 3])
      end
      proxy = w["First"]
      assert_instance_of Xlsxrb::StreamWriter::WorksheetProxy, proxy
      assert_equal "First", w.current_sheet
    end
  end

  test "sheet_view, sheet_format, sheet_properties, and print_options unification across WorksheetBuilder, StreamWriter, and WorksheetProxy" do
    # 1. WorksheetBuilder
    Xlsxrb.build do |b|
      b.sheet("BuilderSheet") do |s|
        # 0 arguments return Value Objects
        assert_instance_of(Xlsxrb::Elements::SheetView, s.sheet_view)
        assert_instance_of(Xlsxrb::Elements::SheetFormat, s.sheet_format)
        assert_instance_of(Xlsxrb::Elements::SheetProperties, s.sheet_properties)
        assert_instance_of(Xlsxrb::Elements::PrintOptions, s.print_options)

        # Keyword arguments return nil
        ret_sv = s.sheet_view(show_grid_lines: false, zoom_scale: 120, show_zeros: false)
        assert_nil(ret_sv)
        assert_false(s.sheet_view.show_grid_lines?)
        assert_false(s.sheet_view.show_zeros?)
        assert_equal(120, s.sheet_view.zoom_scale)

        ret_sf = s.sheet_format(default_row_height: 25.5, default_column_width: 14.0, outline_level_row: 3)
        assert_nil(ret_sf)
        assert_equal(25.5, s.sheet_format.default_row_height)
        assert_equal(14.0, s.sheet_format.default_column_width)
        assert_equal(3, s.sheet_format.outline_level_row)

        ret_sp = s.sheet_properties(tab_color: "FF0000", filter_mode: true, code_name: "SheetCode")
        assert_nil(ret_sp)
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), s.sheet_properties.tab_color)
        assert_true(s.sheet_properties.filter_mode?)
        assert_equal("SheetCode", s.sheet_properties.code_name)

        ret_po = s.print_options(grid_lines: true, headings: false, horizontal_centered: true)
        assert_nil(ret_po)
        assert_true(s.print_options.grid_lines?)
        assert_false(s.print_options.headings?)
        assert_true(s.print_options.horizontal_centered?)

        # Setter methods = accept Hash and Value Object
        s.sheet_view = { zoom_scale: 150 }
        assert_equal(150, s.sheet_view.zoom_scale)
        s.sheet_view = Xlsxrb::Elements::SheetView.new(zoom_scale: 90)
        assert_equal(90, s.sheet_view.zoom_scale)

        s.sheet_format = { default_row_height: 30 }
        assert_equal(30, s.sheet_format.default_row_height)
        s.sheet_format = Xlsxrb::Elements::SheetFormat.new(default_row_height: 22)
        assert_equal(22, s.sheet_format.default_row_height)

        s.sheet_properties = { tab_color: "00FF00" }
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), s.sheet_properties.tab_color)
        s.sheet_properties = Xlsxrb::Elements::SheetProperties.new(tab_color: "0000FF")
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), s.sheet_properties.tab_color)

        s.print_options = { grid_lines: false }
        assert_false(s.print_options.grid_lines?)
        s.print_options = Xlsxrb::Elements::PrintOptions.new(grid_lines: true)
        assert_true(s.print_options.grid_lines?)
      end
    end

    # 2. StreamWriter and WorksheetProxy
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("StreamSheet") do |proxy|
        # 0 arguments via proxy
        assert_instance_of(Xlsxrb::Elements::SheetView, proxy.sheet_view)
        assert_instance_of(Xlsxrb::Elements::SheetFormat, proxy.sheet_format)
        assert_instance_of(Xlsxrb::Elements::SheetProperties, proxy.sheet_properties)
        assert_instance_of(Xlsxrb::Elements::PrintOptions, proxy.print_options)

        # Keyword args return nil
        assert_nil(proxy.sheet_view(show_grid_lines: false, zoom_scale: 125, tab_selected: true))
        assert_false(proxy.sheet_view.show_grid_lines?)
        assert_equal(125, proxy.sheet_view.zoom_scale)
        assert_true(proxy.sheet_view.tab_selected?)

        assert_nil(proxy.sheet_format(default_row_height: 28.0, default_column_width: 16.0, zero_height: true))
        assert_equal(28.0, proxy.sheet_format.default_row_height)
        assert_equal(16.0, proxy.sheet_format.default_column_width)
        assert_true(proxy.sheet_format.zero_height?)

        assert_nil(proxy.sheet_properties(tab_color: "AABBCC", code_name: "CodeStream"))
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFAABBCC"), proxy.sheet_properties.tab_color)
        assert_equal("CodeStream", proxy.sheet_properties.code_name)

        assert_nil(proxy.print_options(headings: true, horizontal_centered: false))
        assert_true(proxy.print_options.headings?)
        assert_false(proxy.print_options.horizontal_centered?)

        # Setters = on proxy
        proxy.sheet_view = { zoom_scale: 110 }
        assert_equal(110, proxy.sheet_view.zoom_scale)
        proxy.sheet_format = { default_row_height: 32 }
        assert_equal(32, proxy.sheet_format.default_row_height)
        proxy.sheet_properties = { tab_color: "112233" }
        assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF112233"), proxy.sheet_properties.tab_color)
        proxy.print_options = { grid_lines: true }
        assert_true(proxy.print_options.grid_lines?)

        proxy.row([1, 2, 3])
      end
    end
  end

  test "WorkbookBuilder and StreamWriter symmetry and top-level utility facade" do
    # 1. WorkbookBuilder getters
    wb = Xlsxrb.build do |b|
      b.core_properties(creator: "Tester")
      assert_equal("Tester", b.core_properties.creator)
      assert_instance_of(Xlsxrb::Elements::CoreProperties, b.core_properties)

      b.app_properties(company: "Acme Corp")
      assert_equal("Acme Corp", b.app_properties.company)
      assert_instance_of(Xlsxrb::Elements::AppProperties, b.app_properties)

      b.custom_property("Department", "Engineering")
      assert_equal("Engineering", b.custom_properties["Department"].value)
      assert_instance_of(Xlsxrb::Elements::CustomProperty, b.custom_properties["Department"])

      b.workbook_protection(lock_structure: true)
      assert_true(b.workbook_protection.lock_structure?)
      assert_instance_of(Xlsxrb::Elements::WorkbookProtection, b.workbook_protection)
      b.workbook_protection = { lock_structure: false }
      assert_false(b.workbook_protection.lock_structure?)

      b.workbook_properties = { update_links: :never, filter_privacy: true }
      assert_true(b.workbook_properties.filter_privacy?)
      assert_instance_of(Xlsxrb::Elements::WorkbookProperties, b.workbook_properties)

      b.workbook_view = { active_sheet_index: 0, first_sheet_index: 0, tab_ratio: 600, show_sheet_tabs: true }
      assert_equal(0, b.workbook_view.active_sheet_index)
      assert_instance_of(Xlsxrb::Elements::WorkbookView, b.workbook_view)

      b.calculation_properties = { full_calculation_on_load: true }
      assert_true(b.calculation_properties.full_calculation_on_load?)
      assert_instance_of(Xlsxrb::Elements::CalculationProperties, b.calculation_properties)

      b.defined_name("TAX_RATE", "0.10")
      assert_equal(1, b.defined_names.size)
      assert_instance_of(Xlsxrb::Elements::DefinedName, b.defined_names.first)
      assert_equal("TAX_RATE", b.defined_names.first.name)

      b.style(:bold_num, bold: true, number_format: "#,##0")
      assert_include(b.styles.keys, "bold_num")

      b.sheet("SheetOne") do |s|
        s.row([Xlsxrb.formula("1+1"), 100])
      end
      assert_equal(["SheetOne"], b.sheet_names)
    end

    # 2. StreamWriter getters and symmetry
    Tempfile.create(["sw_symmetry", ".xlsx"]) do |f|
      Xlsxrb.write(f.path) do |w|
        w.core_properties(creator: "StreamTester")
        assert_equal("StreamTester", w.core_properties.creator)
        assert_instance_of(Xlsxrb::Elements::CoreProperties, w.core_properties)

        w.app_properties(company: "StreamCorp")
        assert_equal("StreamCorp", w.app_properties.company)
        assert_instance_of(Xlsxrb::Elements::AppProperties, w.app_properties)

        w.custom_property("Client", "Beta")
        assert_equal("Beta", w.custom_properties["Client"].value)
        assert_instance_of(Xlsxrb::Elements::CustomProperty, w.custom_properties["Client"])

        w.workbook_protection(lock_structure: true)
        assert_true(w.workbook_protection.lock_structure?)
        assert_instance_of(Xlsxrb::Elements::WorkbookProtection, w.workbook_protection)
        w.workbook_protection = { lock_structure: false }
        assert_false(w.workbook_protection.lock_structure?)

        w.workbook_properties = { update_links: :never, filter_privacy: true }
        assert_true(w.workbook_properties.filter_privacy?)
        assert_instance_of(Xlsxrb::Elements::WorkbookProperties, w.workbook_properties)

        w.workbook_view = { active_sheet_index: 0, first_sheet_index: 0, tab_ratio: 600, show_sheet_tabs: true }
        assert_equal(0, w.workbook_view.active_sheet_index)
        assert_instance_of(Xlsxrb::Elements::WorkbookView, w.workbook_view)

        w.calculation_properties = { full_calculation_on_load: true }
        assert_true(w.calculation_properties.full_calculation_on_load?)
        assert_instance_of(Xlsxrb::Elements::CalculationProperties, w.calculation_properties)

        w.defined_name("DISCOUNT", "0.05")
        assert_equal(1, w.defined_names.size)
        assert_instance_of(Xlsxrb::Elements::DefinedName, w.defined_names.first)
        assert_equal("DISCOUNT", w.defined_names.first.name)

        w.style(:stream_style, italic: true)
        assert_include(w.styles.keys, "stream_style")

        w.sheet("StreamSheet") do |s|
          s.print_titles(rows: 0, columns: "A:B")
          s.row(["Data", 50])
        end
        assert_equal(["StreamSheet"], w.sheet_names)
      end
    end

    # 3. Top-level Xlsxrb write
    Tempfile.create(["ww_test", ".xlsx"]) do |f|
      Xlsxrb.write(f.path, wb, shared_strings: true, compression_level: 6)
      assert_true(File.size(f.path).positive?)
      loaded = Xlsxrb.load(f.path)
      assert_equal(["SheetOne"], loaded.sheet_names)
    end

    data = Xlsxrb.write(wb, shared_strings: false, compression_level: 0)
    assert_instance_of(String, data)
    assert_true(data.start_with?("PK\x03\x04".b))
  end

  test "the exception class Xlsxrb::ValidationError is removed, and the value object of that name stays" do
    assert_false(Xlsxrb.const_defined?(:ValidationError, false))
    assert_raise(NameError) { Xlsxrb::ValidationError }

    error = Xlsxrb::Elements::ValidationError.new(message: "Name is empty")
    assert_equal("Name is empty", error.to_s)
    assert_not_kind_of(Exception, error)
  end

  test "the facade helpers that Colors, parse_ref, and column_letter replace are removed" do
    %i[palette_color to_hex_color split_coordinate].each do |name|
      assert_not_respond_to(Xlsxrb, name)
    end

    assert_equal("0000FF", Xlsxrb::Colors.palette_color(12))
    assert_equal("000080", Xlsxrb::Colors.to_hex(:navy))
    row_index, column_index = Xlsxrb.parse_ref("BC100")
    assert_equal(["BC", 100], [Xlsxrb.column_letter(column_index), row_index + 1])
  end

  test "Xlsxrb.expand_formula shifts references to whole columns and rows, and around the edge of a worksheet" do
    {
      "SUM(A:A)+SUM(1:1)" => "SUM(B:B)+SUM(2:2)",
      "SUM(A:$C)+SUM($B:$C)+SUM($1:3)+SUM($1:$3)" => "SUM(B:$C)+SUM($B:$C)+SUM($1:4)+SUM($1:$3)",
      "S1!A:A+'My A1'!1:2+Jan:Mar!A1+[1]S!B:B" => "S1!B:B+'My A1'!2:3+Jan:Mar!B2+[1]S!C:C",
      "INDEX(b:b,MATCH(A1,A:A,0))" => "INDEX(C:C,MATCH(B2,B:B,0))",
      "A1048576+XFD1" => "B1+A2",
      "SUM(XFD:XFD)+SUM(1048576:1048576)" => "SUM(A:A)+SUM(1:1)",
      "SUM(Table1[A1])+Table1[[#This Row],[B2]]+T[A1'[x]+A1" => "SUM(Table1[A1])+Table1[[#This Row],[B2]]+T[A1'[x]+B2",
      "Tax.A1+x_A1+\\A1+\u58F2A1+A1\u58F2+A1" => "Tax.A1+x_A1+\\A1+\u58F2A1+A1\u58F2+B2",
      "ZZZ:ZZZ+0:1+1:1048577+A0" => "ZZZ:ZZZ+0:1+1:1048577+A0",
      "\"A:A\"&A1#&{1,2;3,4}&1.5" => "\"A:A\"&B2#&{1,2;3,4}&1.5"
    }.each { |formula, shifted| assert_equal(shifted, Xlsxrb.expand_formula(formula, row_delta: 1, column_delta: 1)) }
    assert_equal("XFD1048576", Xlsxrb.expand_formula("A1", row_delta: -1, column_delta: -1))
    assert_equal("a:a+B2", Xlsxrb.expand_formula("a:a+B1", row_delta: 1))
  end

  test "a shared formula reads with its whole columns and rows moved to each cell, in load and read" do
    bytes = Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1]) } })
    io = StringIO.new("".b)
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) do |zip|
      Xlsxrb::Ooxml::ZipWriter.open(io) do |out|
        zip.entry_names.each do |name|
          data = zip.read_entry(name)
          data = data.sub(%r{<sheetData>.*</sheetData>}, <<~XML.delete("\n")) if name.end_with?("sheet1.xml")
            <sheetData><row r="5"><c r="D5"><f t="shared" ref="D5:E6" si="0">SUM(A:A)+SUM(1:1)+SUM(A:$B)</f><v>1</v></c><c r="E5"><f t="shared" si="0"/><v>1</v></c></row>
            <row r="6"><c r="D6"><f t="shared" si="0"/><v>1</v></c></row></sheetData>
          XML
          out.add_binary_entry(name, data.b)
        end
      end
    end
    # What Excel shows for the same file.
    expected = { "D5" => "SUM(A:A)+SUM(1:1)+SUM(A:$B)", "E5" => "SUM(B:B)+SUM(1:1)+SUM(B:$B)", "D6" => "SUM(A:A)+SUM(2:2)+SUM(A:$B)" }
    sheet = Xlsxrb.load(StringIO.new(io.string)).sheet("S")
    assert_equal(expected, expected.keys.to_h { |ref| [ref, sheet[ref].formula_expression] })
    streamed = {}
    Xlsxrb.read(StringIO.new(io.string)) { |s| s.each { |row| row.cells.each { |cell| streamed[cell.ref] = cell.formula_expression } } }
    assert_equal(expected, streamed)
  end

  test "Xlsxrb.expand_formula shifts relative cell references by coordinates or delta" do
    # Simple shift
    assert_equal("A3*2", Xlsxrb.expand_formula("A2*2", from_ref: "B2", to_ref: "B3"))
    assert_equal("B2*2", Xlsxrb.expand_formula("A2*2", from_ref: "A2", to_ref: "B2"))

    # Direct deltas
    assert_equal("A4*2", Xlsxrb.expand_formula("A2*2", row_delta: 2, column_delta: 0))
    assert_equal("C2*2", Xlsxrb.expand_formula("A2*2", row_delta: 0, column_delta: 2))
    assert_equal("C4*2", Xlsxrb.expand_formula("A2*2", row_delta: 2, column_delta: 2))

    # Absolute and mixed references
    assert_equal("$A$1+A3", Xlsxrb.expand_formula("$A$1+A2", from_ref: "B2", to_ref: "B3"))
    assert_equal("A$1+B$1", Xlsxrb.expand_formula("A$1+B$1", from_ref: "A2", to_ref: "A3"))
    assert_equal("$A2+$A3", Xlsxrb.expand_formula("$A1+$A2", from_ref: "B1", to_ref: "B2"))

    # Range references
    assert_equal("SUM(A3:C3)", Xlsxrb.expand_formula("SUM(A2:C2)", from_ref: "D2", to_ref: "D3"))
    assert_equal("AVERAGE(B3:B10)", Xlsxrb.expand_formula("AVERAGE(A3:A10)", from_ref: "A1", to_ref: "B1"))

    # Preserves string literals
    formula = 'SUM(A2:B2) & " Text A1 here " & A2'
    assert_equal('SUM(A3:B3) & " Text A1 here " & A3', Xlsxrb.expand_formula(formula, from_ref: "C2", to_ref: "C3"))

    # Escaped double quotes in string literals
    f_esc = 'A2 & " ""A1"" test "'
    assert_equal('A3 & " ""A1"" test "', Xlsxrb.expand_formula(f_esc, from_ref: "B2", to_ref: "B3"))

    # Sheet prefix
    assert_equal("Sheet1!A3 + 'My Sheet'!B3", Xlsxrb.expand_formula("Sheet1!A2 + 'My Sheet'!B2", from_ref: "C2", to_ref: "C3"))
    assert_equal("S1!B3 + Q1!C3 + 'Q1'!D3 + 'Sales Q1'!$B3 + 'O''Reilly'!E3",
                 Xlsxrb.expand_formula("S1!A2 + Q1!B2 + 'Q1'!C2 + 'Sales Q1'!$B2 + 'O''Reilly'!D2", row_delta: 1, column_delta: 1))
    assert_equal('"don\'t A1" & B3', Xlsxrb.expand_formula('"don\'t A1" & A2', row_delta: 1, column_delta: 1))
    assert_equal("ZZZ1+B3", Xlsxrb.expand_formula("ZZZ1+A2", row_delta: 1, column_delta: 1))

    # ReDoS defense on unmatched single and double quotes
    ["'" * 10_000, '"' * 10_000].each do |adversarial|
      t0 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      assert_equal(adversarial, Xlsxrb.expand_formula(adversarial, row_delta: 1, column_delta: 1))
      elapsed_ms = (Process.clock_gettime(Process::CLOCK_MONOTONIC) - t0) * 1000.0
      assert_operator(elapsed_ms, :<, 50.0) unless defined?(RBS::Test)
    end

    # Functions with numbers
    assert_equal("LOG10(A3)", Xlsxrb.expand_formula("LOG10(A2)", from_ref: "B2", to_ref: "B3"))

    # No shift when delta is zero
    assert_equal("A2*2", Xlsxrb.expand_formula("A2*2", from_ref: "B2", to_ref: "B2"))
    assert_equal("A2*2", Xlsxrb.expand_formula("A2*2", row_delta: 0, column_delta: 0))

    # Empty formula returns ""
    assert_equal("", Xlsxrb.expand_formula("", from_ref: "A1", to_ref: "A2"))

    # Nil formula and invalid/incomplete coordinates raise ArgumentError
    assert_raise(ArgumentError) { Xlsxrb.expand_formula(nil, from_ref: "A1", to_ref: "A2") } unless defined?(RBS::Test)
    assert_raise(ArgumentError) { Xlsxrb.expand_formula("A2*2", from_ref: "invalid", to_ref: "B2") }
    assert_raise(ArgumentError) { Xlsxrb.expand_formula("A2*2", from_ref: "A1") }
    assert_raise(ArgumentError) { Xlsxrb.expand_formula("A2*2", to_ref: "B2") }
  end

  test "property accessors and columns are consistent across builders" do
    # 1. WorksheetBuilder
    Xlsxrb.build do |b|
      b.sheet("Sheet1") do |s|
        # print_area getter/setter
        assert_nil s.print_area
        s.print_area = "A1:E20"
        assert_equal "A1:E20", s.print_area
        s.print_area = nil
        assert_nil s.print_area

        # auto_filter getter/setter
        assert_nil s.auto_filter
        s.auto_filter = "A1:D10"
        assert_equal "A1:D10", s.auto_filter
        s.auto_filter = nil
        assert_nil s.auto_filter

        # columns 0-arg reader
        assert_equal [], s.columns
        s.column(0, width: 15)
        cols = s.columns
        assert_equal 1, cols.size
        assert_instance_of Xlsxrb::Elements::Column, cols.first

        # page_setup
        assert_instance_of Xlsxrb::Elements::PageSetup, s.page_setup
        ret = s.page_setup(orientation: :landscape)
        assert_nil ret
        assert_equal :landscape, s.page_setup.orientation
        s.page_setup = { orientation: :portrait }
        assert_equal :portrait, s.page_setup.orientation

        # page_margins
        assert_nil s.page_margins
        ret = s.page_margins(left: 1.0, right: 1.0)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::PageMargins, s.page_margins
        assert_equal 1.0, s.page_margins.left
        s.page_margins = { left: 0.5 }
        assert_equal 0.5, s.page_margins.left

        # header_footer
        assert_instance_of Xlsxrb::Elements::HeaderFooter, s.header_footer
        ret = s.header_footer(odd_header: "&CTest")
        assert_nil ret
        assert_equal "&CTest", s.header_footer.odd_header
        s.header_footer = { odd_header: "&CUpdated" }
        assert_equal "&CUpdated", s.header_footer.odd_header

        # sheet_protection
        assert_nil s.sheet_protection
        ret = s.sheet_protection(sheet: true, password: "pw")
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SheetProtection, s.sheet_protection
        assert_true s.sheet_protection.sheet?
        s.sheet_protection = false
        assert_nil s.sheet_protection
        s.sheet_protection = true
        assert_true s.sheet_protection.sheet?

        # freeze_pane
        assert_nil s.freeze_pane
        ret = s.freeze_pane(row: 2, column: 1)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::FreezePane, s.freeze_pane
        assert_equal 2, s.freeze_pane.row
        s.freeze_pane = nil
        assert_nil s.freeze_pane

        # split_pane
        assert_nil s.split_pane
        ret = s.split_pane(x_split: 100, y_split: 200)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SplitPane, s.split_pane
        assert_equal 100, s.split_pane.x_split
        s.split_pane = nil
        assert_nil s.split_pane

        # selection
        assert_empty s.selections
        ret = s.selection("B2")
        assert_nil ret
        sel = s.selections.first
        assert_instance_of Xlsxrb::Elements::Selection, sel
        assert_equal "B2", sel.active_cell
        s.selection = { active_cell: "C3" }
        assert_equal "C3", s.selections.first.active_cell

        # sort_state
        assert_nil s.sort_state
        ret = s.sort_state("A1:D10", [{ ref: "B1:B10", descending: true }])
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SortState, s.sort_state
        assert_equal "A1:D10", s.sort_state.ref
        s.sort_state = nil
        assert_nil s.sort_state

        # outline_properties
        assert_equal({}, s.outline_properties.to_h)
        ret = s.outline_properties(summary_below: false)
        assert_nil ret
        assert_equal false, s.outline_properties.summary_below?
        s.outline_properties = { summary_below: true }
        assert_equal true, s.outline_properties.summary_below?

        # print_titles
        assert_nil s.print_titles
        ret = s.print_titles(rows: "1:2")
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::PrintTitles, s.print_titles
        assert_equal "1:2", s.print_titles.rows
        s.print_titles = nil
        assert_nil s.print_titles

        # TableBuilder
        s.row([1, 2])
        s.table("A1:B1") do |t|
          assert_nil t.column("Col1")
          assert_nil t.column("Col2", totals_row_function: :sum)
          tbl_cols = t.columns
          assert_equal 2, tbl_cols.size
          assert_equal "Col1", tbl_cols[0].name
          assert_equal "Col2", tbl_cols[1].name
          assert_equal :sum, tbl_cols[1].totals_row_function
        end
      end
    end

    # 2. StreamWriter and WorksheetProxy
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("StreamSheet") do |s|
        # print_area
        assert_nil s.print_area
        s.print_area = "A1:B10"
        assert_equal "A1:B10", s.print_area
        s.print_area = nil
        assert_nil s.print_area

        # auto_filter
        assert_nil s.auto_filter
        s.auto_filter = "A1:C5"
        assert_equal "A1:C5", s.auto_filter
        s.auto_filter = nil
        assert_nil s.auto_filter

        # columns
        assert_equal [], s.columns
        s.column(0, width: 20)
        assert_equal 1, s.columns.size
        assert_instance_of Xlsxrb::Elements::Column, s.columns.first

        # page_setup
        assert_instance_of Xlsxrb::Elements::PageSetup, s.page_setup
        ret = s.page_setup(orientation: :landscape)
        assert_nil ret
        assert_equal :landscape, s.page_setup.orientation
        s.page_setup = { orientation: :portrait }
        assert_equal :portrait, s.page_setup.orientation

        # page_margins
        assert_nil s.page_margins
        ret = s.page_margins(left: 0.75)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::PageMargins, s.page_margins
        assert_equal 0.75, s.page_margins.left
        s.page_margins = { left: 0.5 }
        assert_equal 0.5, s.page_margins.left

        # header_footer
        assert_instance_of Xlsxrb::Elements::HeaderFooter, s.header_footer
        ret = s.header_footer(odd_header: "Header")
        assert_nil ret
        assert_equal "Header", s.header_footer.odd_header
        s.header_footer = { odd_header: "Updated" }
        assert_equal "Updated", s.header_footer.odd_header

        # sheet_protection
        assert_nil s.sheet_protection
        ret = s.sheet_protection(sheet: true)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SheetProtection, s.sheet_protection
        assert_true s.sheet_protection.sheet?
        s.sheet_protection = nil
        assert_nil s.sheet_protection

        # freeze_pane
        assert_nil s.freeze_pane
        ret = s.freeze_pane(row: 1)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::FreezePane, s.freeze_pane
        s.freeze_pane = nil
        assert_nil s.freeze_pane

        # split_pane
        assert_nil s.split_pane
        ret = s.split_pane(x_split: 50, y_split: 60)
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SplitPane, s.split_pane
        s.split_pane = nil
        assert_nil s.split_pane

        # selection
        assert_empty s.selections
        ret = s.selection("D4")
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::Selection, s.selections.first
        assert_equal "D4", s.selections.first.active_cell
        s.selection = { active_cell: "E5" }
        assert_equal "E5", s.selections.first.active_cell

        # sort_state
        assert_nil s.sort_state
        ret = s.sort_state("A1:C10", [{ ref: "A1:A10", descending: true }])
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::SortState, s.sort_state
        s.sort_state = nil
        assert_nil s.sort_state

        # outline_properties
        assert_equal({}, s.outline_properties.to_h)
        ret = s.outline_properties(summary_below: false)
        assert_nil ret
        assert_equal false, s.outline_properties.summary_below?
        s.outline_properties = { summary_below: true }
        assert_equal true, s.outline_properties.summary_below?

        # print_titles
        assert_nil s.print_titles
        ret = s.print_titles(rows: "1:1")
        assert_nil ret
        assert_instance_of Xlsxrb::Elements::PrintTitles, s.print_titles
        assert_equal "1:1", s.print_titles.rows
        s.print_titles = nil
        assert_nil s.print_titles
      end
    end
  end

  test "builder boolean predicate methods across TableBuilder, DataValidationBuilder, and ConditionalFormatBuilder" do
    # TableBuilder
    tb = Xlsxrb::TableBuilder.new("A1:D10")
    without_warnings do
      assert_equal false, tb.show_row_stripes?
      tb.show_row_stripes = true
      assert_equal true, tb.show_row_stripes?

      assert_equal false, tb.show_column_stripes?
      tb.show_column_stripes = true
      assert_equal true, tb.show_column_stripes?

      assert_equal false, tb.show_first_column?
      tb.show_first_column = true
      assert_equal true, tb.show_first_column?

      assert_equal false, tb.show_last_column?
      tb.show_last_column = true
      assert_equal true, tb.show_last_column?
    end

    assert_equal false, tb.totals_row_shown?
    tb.totals_row_count = 1
    assert_equal true, tb.totals_row_shown?
    tb.totals_row_count = 0
    assert_equal false, tb.totals_row_shown?
    assert_false tb.respond_to?(:totals_row?)
    assert_false tb.respond_to?(:totals_row=)

    assert_equal true, tb.auto_filter?
    tb.auto_filter = false
    assert_equal false, tb.auto_filter?

    assert_false tb.respond_to?(:show_row_stripes)
    assert_false tb.respond_to?(:show_column_stripes)
    assert_false tb.respond_to?(:show_first_column)
    assert_false tb.respond_to?(:show_last_column)
    assert_false tb.respond_to?(:totals_row)
    assert_false tb.respond_to?(:auto_filter)

    # DataValidationBuilder
    dv = Xlsxrb::DataValidationBuilder.new("A1:A10")
    assert_equal false, dv.allow_blank?
    dv.allow_blank = true
    assert_equal true, dv.allow_blank?

    assert_equal false, dv.show_input_message?
    dv.show_input_message = true
    assert_equal true, dv.show_input_message?

    assert_equal false, dv.show_error_message?
    dv.show_error_message = true
    assert_equal true, dv.show_error_message?

    assert_false dv.respond_to?(:allow_blank)
    assert_false dv.respond_to?(:show_input_message)
    assert_false dv.respond_to?(:show_error_message)

    # ConditionalFormatBuilder
    cf = Xlsxrb::ConditionalFormatBuilder.new("B1:B10")
    assert_equal false, cf.bold?
    cf.bold = true
    assert_equal true, cf.bold?

    assert_equal false, cf.italic?
    cf.italic = true
    assert_equal true, cf.italic?

    assert_equal false, cf.stop_if_true?
    cf.stop_if_true = true
    assert_equal true, cf.stop_if_true?

    assert_equal false, cf.above_average?
    cf.type = :above_average
    assert_equal true, cf.above_average?
    cf.above_average = false
    assert_equal false, cf.above_average?
    cf.above_average = true
    assert_equal true, cf.above_average?

    assert_equal false, cf.equal_average?
    cf.equal_average = true
    assert_equal true, cf.equal_average?

    assert_equal false, cf.percent?
    cf.percent = true
    assert_equal true, cf.percent?

    assert_equal false, cf.bottom?
    cf.bottom = true
    assert_equal true, cf.bottom?

    assert_false cf.respond_to?(:bold)
    assert_false cf.respond_to?(:italic)
    assert_false cf.respond_to?(:stop_if_true)
    assert_false cf.respond_to?(:above_average)
    assert_false cf.respond_to?(:equal_average)
    assert_false cf.respond_to?(:percent)
    assert_false cf.respond_to?(:bottom)
  end

  test "multi-sheet threaded comments share person records and emit content type overrides" do
    root_id = "{00000000-0000-0000-0000-000000000001}"
    populate = lambda do |wb|
      wb.sheet("First") do |s|
        s.row(%w[A B])
        s.threaded_comment("A1", "Root comment", author: "Alice", id: root_id)
        s.threaded_comment("A1", "Reply comment", author: "Bob", parent_id: root_id, resolved: true)
      end
      wb.sheet("Second") do |s|
        s.row(%w[C D])
        s.threaded_comment("C1", "Second sheet note", author: "Alice")
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))
      entries = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).read_all
      ct = entries.fetch("[Content_Types].xml")
      assert_include(ct, "/xl/persons/person.xml")
      assert_include(ct, "/xl/threadedComments/threadedComment1.xml")
      assert_include(ct, "/xl/threadedComments/threadedComment2.xml")

      person_doc = REXML::Document.new(entries.fetch("xl/persons/person.xml"))
      persons = REXML::XPath.match(person_doc, "//person")
      assert_equal(%w[Alice Bob], persons.map { |el| el.attributes["displayName"] })
      person_ids = persons.map { |el| el.attributes["id"] }

      %w[xl/threadedComments/threadedComment1.xml xl/threadedComments/threadedComment2.xml].each do |part|
        tc_doc = REXML::Document.new(entries.fetch(part))
        REXML::XPath.each(tc_doc, "//threadedComment") do |el|
          assert_include(person_ids, el.attributes["personId"])
        end
      end

      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([["Root comment", "Alice"], ["Reply comment", "Bob"]], loaded.sheet(0).threaded_comments.map { |c| [c.text, c.author] })
      assert_equal([["Second sheet note", "Alice"]], loaded.sheet(1).threaded_comments.map { |c| [c.text, c.author] })

      stream_authors = []
      Xlsxrb.read(StringIO.new(bytes)) { |s| stream_authors << s.threaded_comments.map { |c| [c.text, c.author] } }
      assert_equal([[["Root comment", "Alice"], ["Reply comment", "Bob"]], [["Second sheet note", "Alice"]]], stream_authors)

      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
      assert_equal([["Second sheet note", "Alice"]], resaved.sheet(1).threaded_comments.map { |c| [c.text, c.author] })
    end

    # Round-trip created_at, resolved, author_id (person.xml userId), and provider_id (person.xml providerId)
    [
      [
        "build",
        lambda {
          Xlsxrb.write(Xlsxrb.build do |w|
            w.sheet("S") do |s|
              s.row([1])
              s.threaded_comment("A1", "Note", author: "Alice", created: "2026-07-01T09:30:00Z", resolved: true, author_id: "u-alice", provider_id: "P")
            end
          end)
        }
      ],
      [
        "stream",
        lambda {
          Xlsxrb.write do |w|
            w.sheet("S") do |s|
              s.row([1])
              s.threaded_comment("A1", "Note", author: "Alice", created: "2026-07-01T09:30:00Z", resolved: true, author_id: "u-alice", provider_id: "P")
            end
          end
        }
      ]
    ].each do |mode, producer|
      bytes = producer.call
      loaded = Xlsxrb.load(StringIO.new(bytes))
      tc = loaded.sheet(0).threaded_comments.first
      assert_equal("Alice", tc.author, mode)
      assert_equal([Time.utc(2026, 7, 1, 9, 30), "2026-07-01T09:30:00Z"], [tc.created, tc.to_h[:created_at]], mode)
      assert_equal(true, tc.resolved?, mode)
      assert_equal("u-alice", tc.author_id, mode)
      assert_equal("P", tc.provider_id, mode)

      stream_tc = Xlsxrb.read(StringIO.new(bytes)) { |ss| break ss.threaded_comments.first }
      assert_equal("u-alice", stream_tc.author_id, mode)
      assert_equal("P", stream_tc.provider_id, mode)

      rewritten = Xlsxrb.write(loaded)
      person_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(rewritten)).read_entry("xl/persons/person.xml")
      assert_include(person_xml, 'userId="u-alice"', mode)
      assert_include(person_xml, 'providerId="P"', mode)

      reloaded_tc = Xlsxrb.load(StringIO.new(rewritten)).sheet(0).threaded_comments.first
      assert_equal("Alice", reloaded_tc.author, mode)
      assert_equal("u-alice", reloaded_tc.author_id, mode)
      assert_equal("P", reloaded_tc.provider_id, mode)
    end

    # When person.xml is absent, author_id falls back to personId from threadedComment
    sample = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1])
        s.threaded_comment("A1", "Orphan", author: "Ghost", id: "{11111111-1111-1111-1111-111111111111}")
      end
    end
    zr = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(sample))
    no_person_io = StringIO.new
    zw = Xlsxrb::Ooxml::ZipWriter.new(no_person_io)
    tc_person_id = nil
    zr.entry_names.each do |name|
      next if name == "xl/persons/person.xml"

      entry = zr.read_entry(name)
      tc_person_id = entry[/personId="([^"]+)"/, 1] if name.include?("threadedComment") && !name.include?("_rels")
      zw.add_binary_entry(name, entry)
    end
    zw.close
    orphan_tc = Xlsxrb.load(StringIO.new(no_person_io.string)).sheet(0).threaded_comments.first
    assert_equal(tc_person_id, orphan_tc.author_id)

    unless defined?(RBS::Test)
      %i[timestamp done user_id].each do |old_key|
        assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.threaded_comment("A1", "Note", old_key => "x") } } }
        assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.threaded_comment("A1", "Note", old_key => "x") } } }
      end
    end
  end

  test "false boolean custom_property persists across WorkbookBuilder, StreamWriter, load, and to_data" do
    built = Xlsxrb.build do |b|
      b.custom_property("Active", false, type: :boolean)
      b.sheet("S") { |s| s.row([1]) }
    end
    assert_equal(false, built.custom_properties["Active"].value)

    mem_bytes = Xlsxrb.write(built)
    stream_bytes = Xlsxrb.write do |w|
      w.custom_property("Active", false, type: :boolean)
      assert_equal(false, w.custom_properties["Active"].value)
      w.sheet("S") { |s| s.row([1]) }
    end

    [mem_bytes, stream_bytes].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(:boolean, loaded.custom_properties["Active"].type)
      assert_equal(false, loaded.custom_properties["Active"].value)

      reloaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))
      assert_equal(false, reloaded.custom_properties["Active"].value)
    end
  end

  test "custom_property infers canonical types and rejects invalid types across build and stream" do
    ts = Time.utc(2026, 3, 4, 5, 6, 7)
    populate = proc do |w|
      w.custom_property("I", 1)
      w.custom_property("F", 1.5)
      w.custom_property("B", true)
      w.custom_property("T", ts)
      w.custom_property("S", "ok")
      w.sheet("S") { |s| s.row([1]) }
    end

    built = Xlsxrb.build(&populate)
    assert_equal(:integer, built.custom_properties["I"].type)
    assert_equal(:float, built.custom_properties["F"].type)
    assert_equal(:boolean, built.custom_properties["B"].type)
    assert_equal(:date, built.custom_properties["T"].type)
    assert_equal(:string, built.custom_properties["S"].type)

    [Xlsxrb.write(built), Xlsxrb.write(&populate)].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([:integer, 1], [loaded.custom_properties["I"].type, loaded.custom_properties["I"].value])
      assert_equal([:float, 1.5], [loaded.custom_properties["F"].type, loaded.custom_properties["F"].value])
      assert_equal([:boolean, true], [loaded.custom_properties["B"].type, loaded.custom_properties["B"].value])
      assert_equal([:date, ts], [loaded.custom_properties["T"].type, loaded.custom_properties["T"].value])
      assert_equal([:string, "ok"], [loaded.custom_properties["S"].type, loaded.custom_properties["S"].value])
    end

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.custom_property("X", 1, type: :bogus) } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.custom_property("X", 1, type: :int) } }
  end

  test "core_properties normalizes created and modified timestamps to UTC Time across build, stream, and load" do
    created = Time.utc(2026, 1, 2, 3, 4, 5)
    populate = proc do |w|
      w.core_properties(created: created, modified: "2026-01-03T04:05:06Z")
      w.sheet("S") { |s| s.row([1]) }
    end

    built = Xlsxrb.build(&populate)
    assert_equal(created, built.core_properties.created)
    assert_equal(Time.utc(2026, 1, 3, 4, 5, 6), built.core_properties.modified)

    [Xlsxrb.write(built), Xlsxrb.write(&populate)].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal(created, loaded.core_properties.created)
      assert_equal(Time.utc(2026, 1, 3, 4, 5, 6), loaded.core_properties.modified)
      assert_instance_of(Time, loaded.core_properties.created)
      assert_instance_of(Time, loaded.core_properties.modified)
    end

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.core_properties(created: "yesterday") } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.core_properties(modified: "yesterday") } }
  end

  test "timestamps given to core_properties, custom_property, and threaded_comment keep their UTC offset across build and stream" do
    local = -> { Time.new(2026, 1, 2, 3, 4, 5, "+09:00") }
    utc = Time.utc(2026, 1, 1, 18, 4, 5)
    given = []
    populate = proc do |w|
      w.core_properties(created: given.push(local.call).last, modified: given.push(local.call).last)
      w.custom_property("Due", given.push(local.call).last)
      w.sheet("S") do |s|
        s.row(["a"])
        s.threaded_comment("A1", "note", created: given.push(local.call).last)
      end
    end

    built = Xlsxrb.build(&populate)
    assert_equal([utc, utc, utc], [built.core_properties.created, built.core_properties.modified, built.custom_properties["Due"].value])
    [Xlsxrb.write(built), Xlsxrb.write(&populate)].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal([utc, utc, utc], [loaded.core_properties.created, loaded.core_properties.modified, loaded.custom_properties["Due"].value])
      assert_equal([utc, "2026-01-01T18:04:05Z"], [loaded.sheets.first.threaded_comments.first.created, loaded.sheets.first.threaded_comments.first.to_h[:created_at]])
    end
    created = local.call
    assert_equal(utc, Xlsxrb::Elements::CoreProperties.new(created: created).created)
    value = local.call
    assert_equal(utc, Xlsxrb::Elements::CustomProperty.new(name: "Due", value: value).value)

    assert_equal(10, (given + [created, value]).size)
    (given + [created, value]).each do |time|
      assert_equal([false, 32_400], [time.utc?, time.utc_offset])
    end
  end

  test "defined_name supports scope: :sheet and column ranges across build, stream, and load" do
    populate = proc do |w|
      w.sheet("First") { |s| s.row([1, 2]) }
      w.sheet("Second") do |s|
        s.row([3, 4])
        s.defined_name("SheetLocal", "$A$1", scope: :sheet)
        s.defined_name("ColRange", columns: 0..1)
        s.defined_name("ColRowRange", columns: 0..1, rows: 0..2)
      end
    end

    built = Xlsxrb.build(&populate)
    [Xlsxrb.write(built), Xlsxrb.write(&populate)].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      local = loaded.defined_names.find { |dn| dn.name == "SheetLocal" }
      assert_equal(1, local.local_sheet_id)
      assert_equal("'Second'!$A$1", local.value)
      assert_equal("'Second'!$A:$B", loaded.defined_names.find { |dn| dn.name == "ColRange" }.value)
      assert_equal("'Second'!$A$1:$B$3", loaded.defined_names.find { |dn| dn.name == "ColRowRange" }.value)
    end

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.defined_name("N", "A!$A$1", scope: :sheet) } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.defined_name("N", "$A$1", scope: :bogus) } } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.defined_name("N", "$A$1", scope: "") } } }
  end

  test "all filterColumn types, button flags, and sortState options roundtrip via build, stream, and to_data" do
    filter_specs = {
      0 => { type: :filters, values: %w[Alpha Beta], blank: true, hidden_button: true },
      1 => { type: :custom, filters: [{ operator: "greaterThanOrEqual", val: "5" }, { operator: "lessThan", val: "50" }], and: true, show_button: false },
      2 => { type: :dynamic, dynamic_type: "aboveAverage" },
      3 => { type: :top10, top: true, percent: false, val: 5 },
      4 => { type: :color_filter, dxf_id: 0, cell_color: false },
      5 => { type: :icon_filter, icon_set: "3Arrows", icon_id: 1 }
    }
    populate = lambda do |wb|
      wb.sheet("S") do |s|
        s.row(%w[A B C D E F])
        s.row(["Alpha", 10, 20, 30, 40, 50])
        s.conditional_format("A2:A2", type: :cell_is, operator: :greater_than, formulas: "0", fill_color: "FFEEEE")
        s.auto_filter = "A1:F2"
        filter_specs.each { |col_id, spec| s.filter_column(col_id, spec) }
        s.sort_state("A2:F2", [{ ref: "B2:B2", descending: true }, { ref: "C2:C2", descending: false }], case_sensitive: true, sort_method: :pin_yin)
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      loaded = Xlsxrb.load(StringIO.new(bytes))
      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))

      [loaded, resaved].each do |wb|
        ws = wb.sheet(0)
        assert_equal("A1:F2", ws.auto_filter)
        assert_equal(filter_specs, ws.filter_columns.transform_values(&:to_spec))
        assert_equal(true, ws.filter_columns[0].hidden_button?)
        assert_equal(false, ws.filter_columns[1].show_button?)
        assert_equal("A2:F2", ws.sort_state.ref)
        assert_equal(true, ws.sort_state.case_sensitive?)
        assert_equal(:pin_yin, ws.sort_state.sort_method)
        assert_equal([{ ref: "B2:B2", descending: true }, { ref: "C2:C2" }], ws.sort_state.conditions.map(&:to_h))
      end

      Xlsxrb.read(StringIO.new(bytes)) do |ss|
        assert_equal(filter_specs, ss.filter_columns.transform_values(&:to_spec))
        assert_equal(:pin_yin, ss.sort_state.sort_method)
        assert_equal([{ ref: "B2:B2", descending: true }, { ref: "C2:C2" }], ss.sort_state.conditions.map(&:to_h))
      end
    end
  end

  test "header_footer_image, comment anchor, and TableBuilder header/totals options roundtrip via build and stream" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*").freeze
    anchor = [2, 10, 1, 5, 5, 10, 6, 4].freeze

    populate = lambda do |wb|
      wb.sheet("S1") do |s|
        s.row(%w[Alpha Beta])
        s.row([10, 20])
        s.header_footer(odd_header: "&L&G", different_first: true, first_footer: "&R&G")
        s.header_footer_image(png, position: :left_header, extension: "png")
        s.header_footer_image(png, position: :right_footer_first, extension: "png")
        s.comment("A1", "Custom anchored note", author: "QA", visible: true,
                                                from_column: 2, from_column_offset: 10, from_row: 1, from_row_offset: 5,
                                                to_column: 5, to_column_offset: 10, to_row: 6, to_row_offset: 4)
        s.table("A1:B2", name: "NoHeaderTbl", columns: %w[Alpha Beta]) do |t|
          assert_nil(t.header_row_count)
          t.header_row_count = 0
          assert_equal(0, t.header_row_count)
          t.totals_row_count = 1
          t.totals_row_shown = false
          assert_false(t.totals_row_shown?)
        end
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      reader = Xlsxrb::Ooxml::Reader.new(bytes)
      table_xml = reader.raw_entry("xl/tables/table1.xml")
      assert_match(/headerRowCount="0"/, table_xml)
      assert_match(/totalsRowShown="0"/, table_xml)
      assert_no_match(/<autoFilter\b/, table_xml)

      loaded = Xlsxrb.load(StringIO.new(bytes))
      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))

      [loaded, resaved].each do |wb|
        ws = wb.sheet("S1")
        assert_equal(%i[left_header right_footer_first], ws.header_footer_images.map(&:position))
        assert_equal([png, png], ws.header_footer_images.map(&:data))
        assert_equal("png", ws.header_footer_images.first.extension)

        cm = ws.comments.first
        assert_equal("Custom anchored note", cm.text)
        assert_true(cm.visible?)
        assert_equal(anchor, cm.vml_anchor)

        tbl = ws.tables.first
        assert_equal(0, tbl.header_row_count)
        assert_false(tbl.header_row_shown?)
        assert_false(tbl.totals_row_shown?)
      end
    end

    [->(&blk) { Xlsxrb.build(&blk) }, ->(&blk) { Xlsxrb.write(StringIO.new, &blk) }].each do |runner|
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.header_footer_image("", position: :left_header) } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.header_footer_image(png, position: :bogus) } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.header_footer_image("logo.png", position: :left_header) } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.image("logo.png") } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.image(png, extension: "jpg") } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.background_image = "logo.png" } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.background_image = { data: png, extension: "jpg" } } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.background_image = { data: png, ext: "png" } } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.image(png, ext: "png") } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.comment("A1", "bad", from_column: "1") } } }
      assert_raise(ArgumentError) { runner.call { |wb| wb.sheet("S") { |s| s.table("A1:A1", columns: %w[A]) { |t| t.header_row_count = -1 } } } }
    end

    Tempfile.create(["xlsxrb-img", ".png"], binmode: true) do |tf|
      tf.write(png)
      tf.flush
      pn = Pathname.new(tf.path)
      wb_io = Xlsxrb.build do |wb|
        wb.sheet("S") do |s|
          s.row([1])
          s.image(pn, from_column: 0, from_row: 0, to_column: 1, to_row: 1)
          s.image(StringIO.new(png), from_column: 2, from_row: 0, to_column: 3, to_row: 1)
          s.background_image = pn
          s.header_footer_image(StringIO.new(png), position: :left_header)
        end
      end
      assert_equal([png, png], wb_io.sheet("S").images.map(&:data))
      assert_equal(png, wb_io.sheet("S").background_image.data)
      assert_equal(png, wb_io.sheet("S").header_footer_images.first.data)
      assert_raise(ArgumentError) { Xlsxrb.build { |wb| wb.sheet("S") { |s| s.image(tf.path) } } }
    end

    jpeg = "\xFF\xD8\xFF\xE0".b + ("\x00" * 16)
    svg = '<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"></svg>'
    webp = "RIFF\x10\x00\x00\x00WEBP".b + ("\x00" * 8)
    tiff = "II*\x00\x08\x00\x00\x00".b
    mem_auto = Xlsxrb.write(Xlsxrb.build do |wb|
      wb.sheet("S") do |s|
        s.image(jpeg)
        s.image(svg)
        s.image(webp)
        s.background_image = tiff
        s.header_footer_image(svg, position: :left_header)
      end
    end)
    stream_auto = Xlsxrb.write do |wb|
      wb.sheet("S") do |s|
        s.image(jpeg)
        s.image(svg)
        s.image(webp)
        s.background_image = tiff
        s.header_footer_image(svg, position: :left_header)
      end
    end
    [mem_auto, stream_auto].each do |bytes|
      loaded = Xlsxrb.load(StringIO.new(bytes))
      ws = loaded.sheet("S")
      assert_equal(%w[image/jpeg image/svg+xml image/webp], ws.images.map(&:content_type))
      assert_equal("tiff", ws.background_image.extension)
      assert_equal("image/tiff", ws.background_image.content_type)
      assert_equal("svg", ws.header_footer_images.first.extension)
      assert_equal("image/svg+xml", ws.header_footer_images.first.content_type)
    end
  end

  test "ChartBuilder data_table, series_axis, gap_width, hole_size, and first_slice_angle roundtrip via build and stream" do
    populate = lambda do |wb|
      wb.sheet("Charts") do |s|
        s.row(%w[Category Q1 Q2])
        s.row(["North", 10, 20])
        s.row(["South", 15, 25])

        s.chart(:column, title: "Sales Bar", from_column: 4, from_row: 0, to_column: 10, to_row: 12) do |c|
          c.series(values: "Charts!$B$2:$B$3", categories: "Charts!$A$2:$A$3", name: "Q1")
          assert_nil(c.gap_width)
          c.gap_width = 75
          assert_equal(75, c.gap_width)
          assert_nil(c.data_table)
          assert_nil(c.data_table(show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true))
          assert_equal({ show_horz_border: true, show_vert_border: true, show_outline: true, show_keys: true }, c.data_table)
        end

        s.chart(:doughnut, title: "Donut", from_column: 4, from_row: 13, to_column: 10, to_row: 25) do |c|
          c.series(values: "Charts!$B$2:$B$3", categories: "Charts!$A$2:$A$3", name: "Share")
          c.hole_size = 60
          c.first_slice_angle = 90
          assert_equal(60, c.hole_size)
          assert_equal(90, c.first_slice_angle)
          c.data_table = true
          assert_equal({ show_horz_border: true, show_vert_border: true, show_outline: true, show_keys: true }, c.data_table)
          c.data_table = false
          assert_nil(c.data_table)
        end

        s.chart(:surface3d, title: "Surface 3D", from_column: 11, from_row: 0, to_column: 17, to_row: 12) do |c|
          c.series(values: "Charts!$B$2:$B$3", categories: "Charts!$A$2:$A$3", name: "Q1")
          c.series(values: "Charts!$C$2:$C$3", categories: "Charts!$A$2:$A$3", name: "Q2")
          assert_nil(c.series_axis(orientation: :max_min, position: :bottom, tick_label_position: :next_to, tick_label_skip: 2))
          assert_equal({ orientation: :max_min, position: :bottom, tick_lbl_pos: :next_to, tick_lbl_skip: 2 }, c.series_axis)
          c.series_axis = { orientation: :max_min, position: :bottom, tick_label_position: :next_to, tick_label_skip: 2 }
        end
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      reader = Xlsxrb::Ooxml::Reader.new(bytes)
      chart1_xml = reader.raw_entry("xl/charts/chart1.xml")
      chart2_xml = reader.raw_entry("xl/charts/chart2.xml")
      chart3_xml = reader.raw_entry("xl/charts/chart3.xml")

      assert_match(%r{<c:gapWidth val="75"/>}, chart1_xml)
      assert_match(%r{<c:dTable>.*<c:showHorzBorder val="1"/>.*<c:showKeys val="1"/>.*</c:dTable>}m, chart1_xml)
      assert_match(%r{<c:firstSliceAng val="90"/>}, chart2_xml)
      assert_match(%r{<c:holeSize val="60"/>}, chart2_xml)
      assert_no_match(/<c:dTable>/, chart2_xml)
      assert_match(%r{<c:serAx>.*<c:orientation val="maxMin"/>.*<c:tickLblPos val="nextTo"/>.*<c:tickLblSkip val="2"/>.*</c:serAx>}m, chart3_xml)

      loaded = Xlsxrb.load(StringIO.new(bytes))
      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))

      [loaded, resaved].each do |wb|
        charts = wb.sheet("Charts").charts
        assert_equal(75, charts[0].gap_width)
        assert_equal({ show_horz_border: true, show_vert_border: true, show_outline: true, show_keys: true }, options_of(charts[0])[:data_table])
        assert_equal(60, options_of(charts[1])[:hole_size])
        assert_equal(90, options_of(charts[1])[:first_slice_ang])
        assert_nil(options_of(charts[1])[:data_table])
        assert_equal(:max_min, options_of(charts[2])[:ser_axis_orientation])
        assert_equal(:next_to, options_of(charts[2])[:ser_axis_tick_lbl_pos])
        assert_equal(2, options_of(charts[2])[:ser_axis_tick_lbl_skip])
      end
    end

    dt_bytes = Xlsxrb.write do |wb|
      wb.sheet("S") do |s|
        s.row(%w[A B])
        s.row(["X", 10])
        s.chart(:column) do |c|
          c.series(values: "S!$B$2:$B$2", categories: "S!$A$2:$A$2")
          c.data_table = true
        end
      end
    end
    assert_match(%r{<c:dTable>.*<c:showKeys val="1"/>.*</c:dTable>}m, Xlsxrb::Ooxml::Reader.new(dt_bytes).raw_entry("xl/charts/chart1.xml"))
  end

  test "StyleBuilder extended border and font properties roundtrip via build and stream" do
    populate = lambda do |wb|
      wb.style(:flat, outline: true, shadow: true, condense: true, extend: true,
                      border_start: { style: :thin, color: "112233" },
                      border_end: { style: :medium, color: "445566" },
                      border_vertical: { style: :dashed, color: "778899" },
                      border_horizontal: { style: :dotted, color: "AABBCC" },
                      border_outline: false)

      wb.style(:nested,
               font: { name: "Arial", outline: true, shadow: false, condense: true, extend: false },
               border: { start: { style: :double, color: "00FF00" }, end: { style: :thick }, vertical: { style: :hair },
                         horizontal: { style: :thin }, diagonal: { style: :thin, up: true }, outline: true })

      wb.style(:block_style) do |s|
        s.outline = true
        s.shadow = true
        s.condense = true
        s.extend = true
        assert_true(s.outline?)
        assert_true(s.shadow?)
        assert_true(s.condense?)
        assert_true(s.extend?)
        s.border_start = { style: :thin, color: "FF0000" }
        s.border_end = { style: :medium }
        s.border_vertical = { style: :dashed }
        s.border_horizontal = { style: :dotted }
        s.border_outline = false
        assert_equal(false, s.border_outline?)
      end

      wb.sheet("Styled") do |s|
        s.row(%w[Flat Nested Block], cell_styles: %i[flat nested block_style])
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      loaded = Xlsxrb.load(StringIO.new(bytes))
      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))

      [loaded, resaved].each do |wb|
        ws = wb.sheet("Styled")
        cell_flat, cell_nested, cell_block = ws.row_at(0).cells

        [cell_flat, cell_block].each do |c|
          xf = wb.styles.cell_format(c.style_index)
          font = wb.styles.font(xf.font_id)
          assert_true(font.outline?)
          assert_true(font.shadow?)
          assert_true(font.condense?)
          assert_true(font.extend?)

          bdr = wb.styles.border(xf.border_id)
          assert_not_nil(bdr.start)
          assert_not_nil(bdr.end)
          assert_equal(:dashed, bdr.vertical.style)
          assert_equal(:dotted, bdr.horizontal.style)
          assert_false(bdr.outline?)
        end

        nested_xf = wb.styles.cell_format(cell_nested.style_index)
        nested_font = wb.styles.font(nested_xf.font_id)
        assert_true(nested_font.outline?)
        assert_false(nested_font.shadow?)
        assert_true(nested_font.condense?)
        assert_false(nested_font.extend?)

        nested_bdr = wb.styles.border(nested_xf.border_id)
        assert_equal(:double, nested_bdr.start.style)
        assert_equal(:thick, nested_bdr.end.style)
        assert_equal(:hair, nested_bdr.vertical.style)
        assert_equal(:thin, nested_bdr.horizontal.style)
        assert_true(nested_bdr.outline?)
      end
    end

    [->(&blk) { Xlsxrb.build(&blk) }, ->(&blk) { Xlsxrb.write(StringIO.new, &blk) }].each do |runner|
      assert_raise(ArgumentError) do
        runner.call do |wb|
          wb.style(:conflict, border: { start: { style: :thin } }, border_start: { style: :thick })
        end
      end
      assert_raise(ArgumentError) do
        runner.call do |wb|
          wb.style(:conflict_font, font: { outline: true }, outline: false)
        end
      end
    end
  end

  test "WorkbookBuilder#cell_style and StreamWriter#cell_style define named cell styles and roundtrip via load" do
    populate = lambda do |wb|
      assert_nil(wb.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 15, font_color: "1F4E79", align_horizontal: :left))
      assert_nil(wb.cell_style("Custom Accent", outline_level: 1, hidden: true, custom_builtin: true) { |s| s.fill_color = "D9E1F2" })
      wb.sheet("Styled") do |s|
        s.row(["Quarterly Report"], cell_styles: "Heading 1")
        s.row(["Section"], cell_styles: "Custom Accent")
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      loaded = Xlsxrb.load(StringIO.new(bytes))
      resaved = Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded)))

      [loaded, resaved].each do |wb|
        styles_by_name = wb.styles.cell_styles.to_h { |cs| [cs.name, cs] }
        assert_include(styles_by_name.keys, "Normal")
        assert_include(styles_by_name.keys, "Heading 1")
        assert_include(styles_by_name.keys, "Custom Accent")

        h1 = styles_by_name.fetch("Heading 1")
        assert_equal(16, h1.builtin_id)
        assert_false(h1.hidden?)
        assert_false(h1.custom_builtin?)

        ca = styles_by_name.fetch("Custom Accent")
        assert_equal(1, ca.outline_level)
        assert_true(ca.hidden?)
        assert_true(ca.custom_builtin?)

        base_xf = wb.styles.cell_style_format(h1.cell_style_format_id)
        assert_equal(15, wb.styles.font(base_xf.font_id).size)
        assert_equal(:left, base_xf.alignment.horizontal)

        ws = wb.sheet("Styled")
        cell_a1_xf = wb.styles.cell_format(ws["A1"].style_index)
        assert_equal(h1.cell_style_format_id, cell_a1_xf.cell_style_format_id)
      end
    end

    [->(&blk) { Xlsxrb.build(&blk) }, ->(&blk) { Xlsxrb.write(StringIO.new, &blk) }].each do |runner|
      assert_raise(ArgumentError) do
        runner.call { |wb| wb.cell_style("Bad", unknown_style_option: true) }
      end
    end
  end

  test "TableBuilder, DataValidationBuilder, and ConditionalFormatBuilder accessors and dxf font roundtrip" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)
    populate = lambda do |wb|
      wb.sheet("SubBuilders") do |s|
        assert_equal("SubBuilders", s.name)
        s.row(%w[Name Score Status])
        s.row(["Alice", 95, "Open"])
        s.row(["Bob", 40, "Done"])

        s.table("A1:C3", name: "ScoresTable", columns: %w[Name Score Status]) do |t|
          assert_true(t.header_row_shown?)
          t.header_row_shown = false
          assert_false(t.header_row_shown?)
          t.header_row_shown = true
          assert_true(t.header_row_shown?)
        end

        s.data_validation("C2:C3") do |dv|
          dv.type = :list
          dv.formula1 = '"Open,Done"'
          assert_false(dv.hide_drop_down?)
          dv.hide_drop_down = true
          assert_true(dv.hide_drop_down?)
          dv.hide_drop_down = false
          assert_false(dv.hide_drop_down?)
          refute_respond_to(dv, :show_drop_down?)
          refute_respond_to(dv, :show_drop_down=)
          assert_nil(dv.ime_mode)
          dv.ime_mode = :hiragana
          assert_equal(:hiragana, dv.ime_mode)
          assert_nil(dv.error)
          dv.error = "Invalid status"
          assert_equal("Invalid status", dv.error)
          assert_nil(dv.prompt)
          dv.prompt = "Choose status"
          assert_equal("Choose status", dv.prompt)
        end

        s.conditional_format("B2:B3") do |cf|
          cf.type = :cell_is
          cf.operator = :greater_than
          cf.formulas = ["80"]
          assert_equal(["80"], cf.formulas)
          cf.font_name = "Courier New"
          cf.font_size = 13
          cf.font_color = "006100"
          cf.pivot = true
          assert_true(cf.pivot?)
          cf.pivot = false
          assert_false(cf.pivot?)
          cf.pivot = true
        end

        s.conditional_format("B2:B3") do |cf|
          cf.type = :color_scale
          cf.color_scale = { colors: %w[F8696B 63BE7B] }
          assert_equal({ colors: %w[F8696B 63BE7B] }, cf.color_scale)
        end

        s.conditional_format("B2:B3") do |cf|
          cf.type = :icon_set
          cf.icon_set = { icon_style: :three_arrows }
          assert_equal({ icon_style: :three_arrows }, cf.icon_set)
        end

        s.conditional_format("B2:B3") do |cf|
          cf.type = :data_bar
          cf.data_bar = { color: "638EC6" }
          assert_equal({ color: "638EC6" }, cf.data_bar)
        end
      end
    end

    mem_bytes = Xlsxrb.write(Xlsxrb.build(&populate))
    stream_bytes = Xlsxrb.write(&populate)

    [mem_bytes, stream_bytes].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))

      reader = Xlsxrb::Ooxml::Reader.new(bytes)
      sheet_xml = reader.raw_entry("xl/worksheets/sheet1.xml")
      styles_xml = reader.raw_entry("xl/styles.xml")

      assert_match(/<conditionalFormatting[^>]*pivot="1"/, sheet_xml)
      assert_match(%r{<dxf>.*<sz val="13"/>.*<name val="Courier New"/>.*</dxf>}m, styles_xml)

      loaded = Xlsxrb.load(StringIO.new(bytes))
      ws = loaded.sheet("SubBuilders")
      assert_equal(4, ws.conditional_formats.size)

      cf_rule = ws.conditional_formats.first
      assert_true(cf_rule.pivot?)
      assert_equal(["80"], cf_rule.formulas)

      dxf_font = loaded.styles.differential_formats.first.font
      assert_equal("Courier New", dxf_font.name)
      assert_equal(13, dxf_font.size)

      dv = ws.data_validations.first
      assert_equal(:hiragana, dv.ime_mode)
      assert_equal("Invalid status", dv.error)
      assert_equal("Choose status", dv.prompt)
    end
  end

  test "group_rows without a block raises ArgumentError on a stream writer and leaves the sheet writable" do
    omit "Calls group_rows without the block its signature requires, which RBS runtime checks reject first" if defined?(RBS::Test)

    io = StringIO.new
    err = capture_stderr do
      Xlsxrb.write(io) do |w|
        w.sheet("S1") do |s|
          error = assert_raise(ArgumentError) { s.group_rows(0..1, outline_level: 1) }
          assert_equal("group_rows needs a block on a stream writer: rows are grouped as they are written. " \
                       "Write the rows of the group inside the block.", error.message)
          assert_raise(ArgumentError) { s.group_rows(outline_level: 8) { s.row([0]) } }
          s.row([1])
          s.group_rows(outline_level: 1) { |sub| sub.row([2]) }
        end
      end
    end
    assert_equal("", err)
    assert_equal([[[1], nil], [[2], 1]], Xlsxrb.load(StringIO.new(io.string)).sheet(0).rows.map { |r| [r.values, r.outline_level] })
  end

  test "StreamWriter raises for a date1904 change after a sheet is started and keeps its properties" do
    early_err = capture_stderr do
      Xlsxrb.write(StringIO.new) do |w|
        w.workbook_properties(date1904: true)
        w.sheet("S1") { |s| s.row([Date.new(2026, 1, 1)]) }
        without_warnings { w.workbook_properties(date1904: true, code_name: "Book") }
        w.workbook_properties = { date1904: true, code_name: "Book2" }
        assert_equal("Book2", w.workbook_properties.code_name)
      end
    end
    assert_equal("", early_err)

    message = "date1904 cannot be changed after a sheet is started: the dates already written are serials of the other " \
              "date system. Set workbook_properties(date1904:) before the first sheet."
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("S1") do |s|
        assert_equal(message, assert_raise(Xlsxrb::Error) { w.workbook_properties(date1904: true, code_name: "Late") }.message)
        s.row([Date.new(2026, 1, 1)])
      end
      assert_equal(message, assert_raise(Xlsxrb::Error) { w.workbook_properties = { date1904: true, code_name: "Late" } }.message)
      assert_false(w.workbook_properties.date1904?)
      assert_nil(w.workbook_properties.code_name)
      w.workbook_properties(date1904: false, code_name: "Kept")
    end
    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_false(loaded.workbook_properties.date1904?)
    assert_equal("Kept", loaded.workbook_properties.code_name)
    # The serial of the 1900 date system, which was in force when the sheet started.
    assert_equal((Date.new(2026, 1, 1) - Date.new(1899, 12, 30)).to_i, loaded.sheet(0).rows[0].cells[0].raw_value.to_i)

    late_off = StringIO.new
    Xlsxrb.write(late_off) do |w|
      w.workbook_properties(date1904: true)
      w.sheet("S1") { |s| s.row([1]) }
      assert_raise(Xlsxrb::Error) { w.workbook_properties = {} }
      assert_raise(Xlsxrb::Error) { w.workbook_properties(date1904: false) }
      assert_true(w.workbook_properties.date1904?)
    end
  end

  test "WorkbookBuilder#default_font preserves initial String font name across incremental updates" do
    wb = Xlsxrb.build(default_font: "Arial") do |w|
      w.default_font(size: 14)
      w.sheet("S1") { |s| s.row(["Hello"]) }
    end

    bytes = Xlsxrb.write(wb)
    loaded = Xlsxrb.load(StringIO.new(bytes))
    base_font = loaded.styles.fonts.first
    assert_equal("Arial", base_font.name)
    assert_equal(14, base_font.size)
  end

  test "Xlsxrb.write accepts Elements::Font for default_font" do
    font = Xlsxrb::Elements::Font.new(name: "Georgia", size: 13)
    bytes = Xlsxrb.write(default_font: font) do |w|
      w.sheet("S1") { |s| s.row(["Hello"]) }
    end

    loaded = Xlsxrb.load(StringIO.new(bytes))
    base_font = loaded.styles.fonts.first
    assert_equal("Georgia", base_font.name)
    assert_equal(13, base_font.size)
  end

  test "load and read agree across all combinations of trim_empty_rows, pad_empty_rows, and pad_empty_cells" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.skip_rows(1)          # row 0 skipped
        s.row([nil, "A"])       # row 1: col 1 "A"
        s.skip_rows(1)          # row 2 skipped
        s.row([nil, nil, "B"])  # row 3: col 2 "B"
        s.row([nil, ""])        # row 4: trailing empty row
      end
    end

    [false, true].product([false, true], [false, true]).each do |trim, pad_rows, pad_cells|
      label = "trim=#{trim}, pad_rows=#{pad_rows}, pad_cells=#{pad_cells}"
      options = { trim_empty_rows: trim, pad_empty_rows: pad_rows, pad_empty_cells: pad_cells }
      ws = Xlsxrb.load(StringIO.new(bytes)).sheet(0)

      # ws.rows always preserves raw sparse XML rows regardless of options.
      assert_equal([1, 3, 4], ws.rows.map(&:index), label)

      load_rows = ws.each_row(**options).map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }
      load_vals = ws.each_row_values(**options).to_a
      load_cells = ws.each_cell(**options).map { |c| [c.row_index, c.column_index, c.value] }
      assert_equal(load_rows, ws.each(**options).map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }, label)

      stream_rows = nil
      stream_vals = nil
      stream_cells = nil
      Xlsxrb.read(StringIO.new(bytes)) do |ss|
        stream_rows = ss.each_row(**options).map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }
        stream_vals = ss.each_row_values(**options).to_a
        stream_cells = ss.each_cell(**options).map { |c| [c.row_index, c.column_index, c.value] }
        assert_equal(stream_rows, ss.each(**options).map { |r| [r.index, r.cells.map { |c| [c.column_index, c.value] }] }, label)
      end

      assert_equal(stream_rows, load_rows, "each_row mismatch (#{label})")
      assert_equal(stream_vals, load_vals, "each_row_values mismatch (#{label})")
      assert_equal(stream_cells, load_cells, "each_cell mismatch (#{label})")
    end

    ws_default = Xlsxrb.load(StringIO.new(bytes)).sheet(0)
    load_override = ws_default.each_cell(trim_empty_rows: true, pad_empty_rows: true, pad_empty_cells: true).map { |c| [c.row_index, c.column_index, c.value] }
    assert_equal([[1, 0, nil], [1, 1, "A"], [3, 0, nil], [3, 1, nil], [3, 2, "B"]], load_override)
  end

  test "Deprecation.warn with uplevel: nil names the caller of library code that was evaluated from a String" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    evaluated = Module.new
    library_path = File.expand_path("../lib/xlsxrb/evaluated.rb", __dir__)
    # The code is given a path inside the library on purpose.
    evaluated.module_eval("def self.call = Xlsxrb::Deprecation.warn('evaluated', uplevel: nil)", library_path, 1) # rubocop:disable Style/EvalWithLocation
    line = __LINE__ + 1
    warnings = capture_warnings { evaluated.call }
    assert_equal("#{__FILE__}:#{line}: warning: [Xlsxrb DEPRECATION] evaluated\n", warnings)
  end

  test "Xlsxrb.load and Xlsxrb.read warn once for row iteration options, which still set the default of every sheet" do
    omit "Compares the line a warning names, which is the wrapper's under RBS runtime checks" if defined?(RBS::Test)

    bytes = Xlsxrb.write do |w|
      %w[One Two].each do |name|
        w.sheet(name) do |s|
          s.skip_rows(1)
          s.row([nil, name])
          s.row([nil, ""])
        end
      end
    end
    message = lambda do |entry_point, line|
      "#{__FILE__}:#{line}: warning: [Xlsxrb DEPRECATION] Passing trim_empty_rows:, pad_empty_rows:, or pad_empty_cells: to #{entry_point} is deprecated " \
        "and will raise ArgumentError in 0.4.0; pass them to each, each_row, each_cell, or each_row_values of a sheet.\n"
    end
    cells = ->(sheet, **options) { sheet.each_row(**options).map { |row| [row.index, row.cells.map(&:value)] } }
    kept = ->(worksheet) { worksheet.to_h.values_at(:trim_empty_rows, :pad_empty_rows, :pad_empty_cells) }

    loaded = nil
    assert_equal("", capture_warnings { loaded = Xlsxrb.load(StringIO.new(bytes)) })
    assert_equal([[[1, ["One"]], [2, [""]]], [[1, ["Two"]], [2, [""]]]], loaded.sheets.map { |sheet| cells.call(sheet) })
    assert_equal([[false, false, false]] * 2, loaded.sheets.map { |sheet| kept.call(sheet) })

    { trim_empty_rows: [[1, ["One"]]], pad_empty_rows: [[0, []], [1, ["One"]], [2, [""]]], pad_empty_cells: [[1, [nil, "One"]], [2, [nil, ""]]] }.each_with_index do |(name, expected), position|
      flags = Array.new(3) { |index| index == position }
      line = __LINE__ + 1
      warnings = capture_warnings { loaded = Xlsxrb.load(StringIO.new(bytes), name => true) }
      assert_equal(message.call("Xlsxrb.load", line), warnings, name.inspect)
      assert_equal(expected, cells.call(loaded.sheet(0)), name.inspect)
      assert_equal(expected, cells.call(Xlsxrb.load(StringIO.new(bytes)).sheet(0), name => true), name.inspect)
      assert_equal([flags, flags], loaded.sheets.map { |sheet| kept.call(sheet) })
      # The keyword is what goes away, so false warns too.
      assert_equal(message.call("Xlsxrb.load", __LINE__), capture_warnings { loaded = Xlsxrb.load(StringIO.new(bytes), name => false) })
      assert_equal([[false, false, false]] * 2, loaded.sheets.map { |sheet| kept.call(sheet) })

      streamed = []
      materialized = []
      line = __LINE__ + 2
      warnings = capture_warnings do
        Xlsxrb.read(StringIO.new(bytes), name => true) do |sheet|
          streamed << cells.call(sheet)
          materialized << kept.call(sheet.load)
        end
      end
      assert_equal(message.call("Xlsxrb.read", line), warnings, name.inspect)
      assert_equal(expected, streamed.first, name.inspect)
      assert_equal([flags, flags], materialized)
      assert_equal(message.call("Xlsxrb.read", __LINE__), capture_warnings { Xlsxrb.read(StringIO.new(bytes), name => false) { |sheet| streamed << cells.call(sheet) } })
      assert_equal(cells.call(loaded.sheet(1)), streamed.last)
    end

    assert_equal("", capture_warnings { Xlsxrb.read(StringIO.new(bytes)) { |sheet| assert_equal([false, false, false], kept.call(sheet.load)) } })
  end

  test "cell reference and range arguments and hyperlink targets are validated at build and stream time" do
    runners = {
      "build" => ->(&blk) { Xlsxrb.build { |w| w.sheet("S", &blk) } },
      "stream" => ->(&blk) { Xlsxrb.write { |w| w.sheet("S", &blk) } }
    }

    runners.each do |label, run|
      bad_refs = ["not a ref", "zzz!", "", "XFE1", "A1048577"]
      bad_refs.unshift(0) unless defined?(RBS::Test)
      bad_refs.each do |bad_ref|
        assert_raise(ArgumentError, "#{label} comment #{bad_ref.inspect}") { run.call { |s| s.comment(bad_ref, "x") } }
        assert_raise(ArgumentError, "#{label} threaded_comment #{bad_ref.inspect}") { run.call { |s| s.threaded_comment(bad_ref, "x", author: "A") } }
        assert_raise(ArgumentError, "#{label} cell_watch #{bad_ref.inspect}") { run.call { |s| s.cell_watch(bad_ref) } }
      end

      bad_ranges = ["not a ref", "zz!", "", "A1:", "A1:B2:C3"]
      bad_ranges.unshift(0) unless defined?(RBS::Test)
      bad_ranges.each do |bad_range|
        assert_raise(ArgumentError, "#{label} hyperlink #{bad_range.inspect}") { run.call { |s| s.hyperlink(bad_range, "https://example.com") } }
        assert_raise(ArgumentError, "#{label} auto_filter #{bad_range.inspect}") { run.call { |s| s.auto_filter = bad_range } }
        assert_raise(ArgumentError, "#{label} table #{bad_range.inspect}") { run.call { |s| s.table(bad_range, columns: ["A"]) } }
        assert_raise(ArgumentError, "#{label} ignored_error #{bad_range.inspect}") { run.call { |s| s.ignored_error(bad_range, evaluation_error: true) } }
        assert_raise(ArgumentError, "#{label} protected_range #{bad_range.inspect}") { run.call { |s| s.protected_range("r", bad_range) } }
        assert_raise(ArgumentError, "#{label} data_validation #{bad_range.inspect}") { run.call { |s| s.data_validation(bad_range, type: :list, list: ["a"]) } }
        assert_raise(ArgumentError, "#{label} conditional_format #{bad_range.inspect}") { run.call { |s| s.conditional_format(bad_range, type: :expression, formulas: "1") } }
      end

      assert_raise(ArgumentError, "#{label} hyperlink missing target") { run.call { |s| s.hyperlink("A1") } }
      assert_raise(ArgumentError, "#{label} hyperlink empty url") { run.call { |s| s.hyperlink("A1", "") } }
      assert_raise(ArgumentError, "#{label} hyperlink empty location") { run.call { |s| s.hyperlink("A1", location: "") } }
      assert_raise(ArgumentError, "#{label} hyperlink object empty url") { run.call { |s| s.hyperlink("A1", Xlsxrb::Elements::Hyperlink.new(url: "")) } }

      # Valid references continue to succeed
      run.call do |s|
        s.row(["ok"])
        s.hyperlink("A1:B1", "https://example.com")
        s.hyperlink("A2", location: "S!B1")
        s.comment("A1", "note")
        s.threaded_comment("A1", "thread", author: "A")
        s.cell_watch("A1")
        s.auto_filter = "A1:B2"
        s.auto_filter = nil
        s.ignored_error("A1:B2 C3", evaluation_error: true)
        s.protected_range("r", "A1:B2")
        s.data_validation("A1:B2", type: :list, list: ["a"])
        s.conditional_format("A1:B2", type: :expression, formulas: "1")
        s.table("A1:A2", columns: ["H"])
      end
    end
  end

  test "build and stream reject table and defined names that differ only in width or kana type, as Excel does" do
    { "build" => ->(&blk) { Xlsxrb.build(&blk) }, "stream" => ->(&blk) { Xlsxrb.write(&blk) } }.each do |label, run|
      assert_raise_message("Duplicate defined name #{"n_\u3042".inspect}", "#{label} defined names") do
        run.call do |w|
          w.sheet("S") { |s| s << [1, 2] }
          w.defined_name("n_\u30A2", "S!$A$1")
          w.defined_name("n_\u3042", "S!$B$1")
        end
      end
      assert_raise_message("Duplicate table name: #{"\uFF33ales".inspect}", "#{label} table names") do
        run.call do |w|
          w.sheet("S1") { |s| s.table("A1:B2", columns: %w[A B], name: "Sales") }
          w.sheet("S2") { |s| s.table("A1:B2", columns: %w[A B], name: "\uFF33ales") }
        end
      end
      assert_nothing_raised("#{label} dakuten stays distinct") do
        run.call do |w|
          w.sheet("S") { |s| s << [1, 2] }
          w.defined_name("n_\u30AB", "S!$A$1")
          w.defined_name("n_\u30AC", "S!$B$1")
        end
      end
    end
  end

  test "build and stream reject table column names that Excel treats as the same name" do
    { "build" => ->(&blk) { Xlsxrb.build(&blk) }, "stream" => ->(&blk) { Xlsxrb.write(&blk) } }.each do |label, run|
      assert_raise_message("duplicate table column name: #{"\u3042".inspect}", label) do
        run.call { |w| w.sheet("S") { |s| s.table("A1:B2", columns: %W[\u30A2 \u3042], name: "T") } }
      end
    end
  end

  test "build and stream compare sheet names and defined name scopes as Excel does" do
    { "build" => ->(&blk) { Xlsxrb.build(&blk) }, "stream" => ->(&blk) { Xlsxrb.write(&blk) } }.each do |label, run|
      assert_raise_message("Sheet name '\u3057\u30FC\u3068' is already used. Excel requires unique sheet names.", "#{label} kana sheet") do
        run.call do |w|
          w.sheet("\u30B7\u30FC\u30C8") { |s| s << [1] }
          w.sheet("\u3057\u30FC\u3068") { |s| s << [1] }
        end
      end
      assert_raise_message("Duplicate defined name \"rate\" in scope #{"\uFF44ata".inspect}", "#{label} scoped defined names") do
        run.call do |w|
          w.sheet("Data") { |s| s << [1] }
          w.defined_name("Rate", "1", scope: "Data")
          w.defined_name("rate", "2", scope: "\uFF44ata")
        end
      end
    end

    data = Xlsxrb.write do |w|
      w.sheet("Data") { |s| s << [1] }
      w.sheet("\u30B8\u30FC\u30C8") { |s| s << [1] }
      w.defined_name("Rate", "1", scope: "\uFF44ata")
    end
    loaded = Xlsxrb.load(StringIO.new(data))
    assert_equal(%W[Data \u30B8\u30FC\u30C8], loaded.sheets.map(&:name))
    assert_equal([0], loaded.defined_names.map(&:local_sheet_id))
  end

  test "strict build and stream reject overlapping merges, duplicate table names, and duplicate defined names" do
    runners = {
      "build" => ->(&blk) { Xlsxrb.build(&blk) },
      "stream" => ->(&blk) { Xlsxrb.write(&blk) }
    }

    runners.each do |label, run|
      assert_raise(ArgumentError, "#{label} overlapping merge") do
        run.call do |w|
          w.sheet("S") do |s|
            s.merge("A1:B2")
            s.merge("B2:C3")
          end
        end
      end
      assert_raise(ArgumentError, "#{label} inverted merge") do
        run.call { |w| w.sheet("S") { |s| s.merge("B2:A1") } }
      end
      assert_raise(ArgumentError, "#{label} same-sheet dup table") do
        run.call do |w|
          w.sheet("S") do |s|
            s.table("A1:B2", columns: %w[A B], name: "Sales")
            s.table("D1:E2", columns: %w[A B], name: "sales")
          end
        end
      end
      assert_raise(ArgumentError, "#{label} cross-sheet dup table") do
        run.call do |w|
          w.sheet("S1") { |s| s.table("A1:B2", columns: %w[A B], name: "Sales") }
          w.sheet("S2") { |s| s.table("A1:B2", columns: %w[A B], name: "SALES") }
        end
      end
      assert_raise(ArgumentError, "#{label} cross-sheet dup table display_name") do
        run.call do |w|
          w.sheet("S1") { |s| s.table("A1:B2", columns: %w[A B], name: "TableOne", display_name: "Disp") }
          w.sheet("S2") { |s| s.table("A1:B2", columns: %w[A B], name: "TableTwo", display_name: "disp") }
        end
      end
      assert_raise(ArgumentError, "#{label} dup global defined_name") do
        run.call do |w|
          w.defined_name("Tax", "0.1")
          w.defined_name("tax", "0.2")
        end
      end
      assert_raise(ArgumentError, "#{label} dup sheet-scoped defined_name") do
        run.call do |w|
          w.sheet("S1") do |s|
            s.defined_name("Local", "$A$1", scope: :sheet)
            s.defined_name("LOCAL", "$B$1", scope: :sheet)
          end
        end
      end
      assert_raise(ArgumentError, "#{label} cross-sheet collision in same scope") do
        run.call do |w|
          w.defined_name("Shared", "0.1", scope: "S1")
          w.sheet("S1") { |s| s.defined_name("shared", "$A$1", scope: :sheet) }
        end
      end
      # Same name in distinct scopes succeeds
      run.call do |w|
        w.defined_name("Rate", "0.1")
        w.sheet("S1") { |s| s.defined_name("Rate", "$A$1", scope: :sheet) }
        w.sheet("S2") { |s| s.defined_name("Rate", "$A$1", scope: :sheet) }
      end
    end
  end

  test "SpreadsheetML colors unify on Elements::Color across build, stream, and load (ADR 0032)" do
    c_red = Xlsxrb::Elements::Color.new(rgb: "FFFF0000")
    c_blue = Xlsxrb::Elements::Color.new(rgb: "FF0000FF")
    c_theme = Xlsxrb::Elements::Color.new(theme: 4, tint: 0.25)
    c_idx = Xlsxrb::Elements::Color.new(indexed: 12)
    c_auto = Xlsxrb::Elements::Color.new(auto: true)

    build_proc = lambda do |w|
      w.style(:styled, font_color: :red, fill_color: { theme: 4, tint: 0.25 }, border: { left: { style: :thin, color: c_idx } })
      w.style(:grad, fill_gradient: { type: :linear, degree: 90, stops: [{ position: 0, color: "#0000FF" }, { position: 1, color: c_auto }] })
      w.sheet("S1", tab_color: :red) do |s|
        s.row([1, 2, Xlsxrb.rich_text(["hi", { color: "0000FF" }])], cell_styles: [:styled, :grad, nil])
        s.sparkline_group(sparklines: [{ formula: "S1!A1:B1", sqref: "D1" }], color_series: "#0000FF", color_high: c_theme)
        s.conditional_format("A1:B1", type: :color_scale, color_scale: { colors: [:red, "0000FF"] })
      end
    end

    built = Xlsxrb.build(&build_proc)
    built_bytes = Xlsxrb.write(built)
    stream_bytes = Xlsxrb.write(&build_proc)

    [built, Xlsxrb.load(StringIO.new(built_bytes)), Xlsxrb.load(StringIO.new(stream_bytes))].each do |wb|
      ws = wb.sheet("S1")
      assert_equal(c_red, ws.tab_color)
      assert_equal(c_blue, ws.sparkline_groups.first.color_series)
      assert_equal(c_theme, ws.sparkline_groups.first.color_high)
      assert_equal(c_blue, ws["C1"].value.runs.first.font.color)
      assert_equal([c_red, c_blue], ws.conditional_formats.first.color_scale[:colors].map { |c| Xlsxrb::Elements::Color.normalize(c) })
      styled_xf = wb.styles.cell_format(ws["A1"].style_index)
      assert_equal(c_red, wb.styles.font(styled_xf.font_id).color)
      assert_equal(c_theme, wb.styles.fill(styled_xf.fill_id).foreground_color)
      assert_equal(c_idx, wb.styles.border(styled_xf.border_id).left.color)
      grad_xf = wb.styles.cell_format(ws["B1"].style_index)
      stops = wb.styles.fill(grad_xf.fill_id).gradient.stops
      assert_equal([c_blue, c_auto], stops.map(&:color))
    end

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:bad, font_color: "red") } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.style(:bad, fill_color: "GGGGGG") } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.tab_color = "red" } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sparkline_group(sparklines: [], color_series: "red") } } }
    assert_raise(ArgumentError) { Xlsxrb.write { |w| w.sheet("S") { |s| s.sparkline_group(sparklines: [], color_series: "GGGGGG") } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.conditional_format("A1:A2", type: :cell_is, operator: :greater_than, formulas: "1", fill_color: "red") } } }
  end
end
