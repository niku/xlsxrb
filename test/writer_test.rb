# frozen_string_literal: true

require "test_helper"
require "tempfile"
require_relative "support/excel_rules"

# These tests are in a class of their own so that mutant selects them, and only them, for the
# methods that build and write the cells of a row.
class CellWritingTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::WorksheetWriter#shared_string_index"
  cover "Xlsxrb::Ooxml::WorksheetWriter#resolve_style_id"
  cover "Xlsxrb::Ooxml::WorksheetWriter#escape_text"
  cover "Xlsxrb::Ooxml::WorkbookWriter#escape_text"
  cover "Xlsxrb::WorksheetBuilder::PendingRow#named_cells"
  cover "Xlsxrb::WorksheetBuilder::PendingRow#unstyled_cells"

  test "every text of a cell or a comment asks Excel to keep the white space at its start and its end" do
    rich = Xlsxrb.rich_text(["bold ", { bold: true }], " plain", "end")
    texts = [" lead", "trail ", "\nline", "line\n", " ", " <&> ", "in side", "in\nside"]
    content = lambda do |w|
      w.style(:red, font_color: "FF0000")
      w.sheet("S") do |s|
        s.row([*texts, rich])
        s.row([*texts, rich], cell_styles: Array.new(texts.size + 1, :red))
        s.comment("A1", " comment ", author: "A")
        s.comment("B1", "comment", author: "A")
        s.comment("C1", rich, author: "A")
      end
    end
    keep = '<t xml:space="preserve">'
    rich_tags = ["#{keep}bold ", "#{keep} plain", "<t>end"]
    cell_tags = ["#{keep} lead", "#{keep}trail ", "#{keep}\nline", "#{keep}line\n", "#{keep} ", "#{keep} &lt;&amp;&gt; ", "<t>in side", "<t>in\nside", *rich_tags]
    comment_tags = ["#{keep} comment ", "<t>comment", *rich_tags]
    [true, false].each do |shared_strings|
      [Xlsxrb.write(Xlsxrb.build(&content), shared_strings: shared_strings), Xlsxrb.write(shared_strings: shared_strings, &content)].each do |bytes|
        parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
        tags = %w[xl/sharedStrings.xml xl/worksheets/sheet1.xml xl/comments1.xml].map { |name| parts.fetch(name, "").b.scan(/<t(?: [^>]*)?>[^<]*/) }
        assert_equal([shared_strings ? cell_tags : [], shared_strings ? [] : cell_tags * 2, comment_tags], tags)
        assert_equal([[*texts, rich]] * 2, Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.map { |row| row.cells.map(&:value) })
      end
    end
  end

  test "a workbook in memory writes each text of its cells once into the shared strings" do
    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "rich" }])
    workbook = Xlsxrb.build do |w|
      %w[S T].each { |name| w.sheet(name) { |s| s.row(["both", rich, name, "both", Xlsxrb.formula('"a"&"b"', cached_value: "ab")]) } }
    end
    bytes = Xlsxrb.write(workbook)
    xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/sharedStrings.xml") }
    assert_equal(%w[both rich S T], xml.scan(%r{<t[^>]*>([^<]*)</t>}).flatten)
    values = [["both", rich, "S", "both", "ab"], ["both", rich, "T", "both", "ab"]]
    [bytes, Xlsxrb.write(workbook, shared_strings: false)].each do |written|
      assert_equal(values, Xlsxrb.load(StringIO.new(written)).sheets.map { |sheet| sheet.rows.first.values })
    end
  end

  test "a row without cell styles is built with the same cells as one with an empty style for each" do
    values = ["text", "", nil, 0, 7, -1, 65_535, 65_536, 2**70, -(2**70), 1.5, -0.0, 1e300, true, false, BigDecimal("1.50"),
              Xlsxrb.formula("A1+1", cached_value: 2), Xlsxrb.formula("A1"), Xlsxrb::Elements::RichText.new(runs: [{ text: "r" }]), nil]
    [false, true].each do |date1904|
      plain, listed = [nil, [nil] * values.size].map do |cell_styles|
        Xlsxrb.build do |w|
          w.workbook_properties(date1904: date1904)
          w.sheet("S") { |s| s.row(values, cell_styles: cell_styles) }
        end.sheets.first.rows.first.cells
      end
      state = ->(cell) { cell.instance_variables.to_h { |name| [name, cell.instance_variable_get(name)] } }
      assert_equal(listed.map(&state), plain.map(&state))
      assert_equal([0, 1, 3, 4], plain.first(4).map(&:column_index))
      assert_true(plain.all?(&:frozen?))
      assert_equal((2**70).to_s, plain[7].raw_value)
    end
  end

  test "both writers of cell text escape and encode it alike" do
    expected = {
      "plain text\t1\n2\r3\x7F" => "plain text\t1\n2\r3\x7F", "a&b" => "a&amp;b", "<" => "&lt;", ">" => "&gt;", '"' => "&quot;", "'" => "&apos;",
      "\0" => "_x0000_", "\b" => "_x0008_", "\v" => "_x000B_", "\f" => "_x000C_", "\x0E" => "_x000E_", "\x1F" => "_x001F_",
      "_x0041_" => "_x005F_x0041_", "_x" => "_x", "é&" => "é&amp;", "é".b => "é", "a".b => "a", "a\uFFFE" => "a_xFFFE_", 12 => "12",
      "<<&&" => "&lt;&lt;&amp;&amp;", "é<<" => "é&lt;&lt;",
      "é_x0041_" => "é_x005F_x0041_", "é_x" => "é_x", "é\0" => "é_x0000_", "é\x1F" => "é_x001F_", "é\uFFFF" => "é_xFFFF_", "é\t\n\r\x7F\uE000\uFFFD\u{10FFFF}" => "é\t\n\r\x7F\uE000\uFFFD\u{10FFFF}"
    }
    [Xlsxrb::Ooxml::WorksheetWriter, Xlsxrb::Ooxml::WorkbookWriter].each do |writer|
      expected.each { |text, xml| assert_equal(xml, writer.allocate.send(:escape_text, text), "#{writer}: #{text.inspect}") }
    end
  end

  test "a pending row gives each cell its value, the index of its style, and the number format of the style" do
    row = ->(index, values, styles, width) { Xlsxrb::WorksheetBuilder::PendingRow.new(index, values, styles, width, nil, false, false, false, nil, nil, 0) }
    read = ->(cells) { cells.map { |cell| [cell.column_index, cell.value, cell.raw_value, cell.style_index, cell.number_format, cell.date1904?, cell.valid?] } }

    listed = row.call(0, ["a", nil, 1.5, nil, nil, true, 2], [:bold, 1, nil, nil, :default, 9], 8)
    expected = [[0, "a", "a", nil, nil], [1, nil, nil, 1, "0.00"], [2, 1.5, "1.5", nil, nil], [4, nil, nil, 0, "General"], [5, true, "1", 9, nil], [6, 2, "2", nil, nil]]
    assert_equal(expected.map { |cell| [*cell, false, true] }, read.call(listed.named_cells(["General", "0.00"])))
    assert_equal(expected.map { |cell| [*cell, true, true] }, read.call(listed.named_cells(["General", "0.00"], true)))
    assert_equal([nil], listed.named_cells.map(&:number_format).uniq)
    assert_equal([[0, 1, "1", nil, nil, false, true], [1, nil, nil, nil, nil, false, true]], read.call(row.call(0, [1], :bold, 2).named_cells))

    plain = row.call(0, ["a", nil, 7, -1, 1.5, true], nil, 7)
    assert_equal([[0, "a", "a"], [2, 7, "7"], [3, -1, "-1"], [4, 1.5, "1.5"], [5, true, "1"]].map { |cell| [*cell, nil, nil, true, true] }, read.call(plain.named_cells([], true)))
    assert_equal([true], plain.named_cells.map { |cell| cell.raw_value.frozen? }.uniq)

    wide = [1, *[nil] * 16_383, 2]
    [nil, :bold].each do |styles|
      cells = row.call(0, wide, styles, 16_385).named_cells
      assert_equal([[0, 1, true], [16_384, 2, false]], cells.reject { |cell| cell.value.nil? }.map { |cell| [cell.column_index, cell.value, cell.valid?] })
      assert_equal([[0, 1, false]], row.call(1_048_576, [1], styles, 1).named_cells.map { |cell| [cell.column_index, cell.value, cell.valid?] })
    end
  end

  test "every kind of cell of a row is written under its reference, its style, and its shared text" do
    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "rich" }])
    values = ["old", "new", rich, 0, 65_535, 65_536, -1, 1.5, true, false, nil, DateTime.new(2023, 1, 1, 12), Date.new(2023, 1, 1), BigDecimal("1.50"),
              Xlsxrb::Elements::CellError.new(code: "#N/A")]
    written = [["s", 0], ["s", 65_536], ["s", 65_537], [nil, 0], [nil, 65_535], [nil, 65_536], [nil, -1], [nil, 1.5], ["b", 1], ["b", 0], [nil, nil], [nil, 44_927.5], [nil, 44_927], [nil, "1.5"], ["e", "#N/A"]]
    letters = [*"A".."O"]
    texts = ["old", *Array.new(65_535, &:to_s)]
    index = { "old" => 0 }
    write = lambda do |cells, **options|
      io = StringIO.new
      writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
      writer.write_row(4, cells, **options)
      writer.finish
      io.string[%r{<row.*</row>}m]
    end
    cells = ->(style) { values.each_with_index.map { |value, column| Xlsxrb::Elements::Cell.new(row_index: 4, column_index: column, value: value, style_index: style) } }
    [nil, 3].each do |style|
      expected = written.zip(letters).map do |(type, value), letter|
        start = "<c r=\"#{letter}5\"#{%( s="#{style}") if style}#{%( t="#{type}") if type}"
        value.nil? ? "#{start}/>" : "#{start}><v>#{value}</v></c>"
      end
      assert_equal("<row r=\"5\">#{expected.join}</row>", write.call(cells.call(style), sst_index: index, sst: texts))
    end
    assert_equal(["new", rich], texts.last(2))
    assert_equal([65_536, 65_537, 65_538], [index["new"], index[rich], texts.size])

    formula = Xlsxrb::Elements::Cell.new(row_index: 4, column_index: 1, value: 2, formula: "A5+1")
    elsewhere = Xlsxrb::Elements::Cell.new(row_index: 8, column_index: 2, value: 7)
    mixed = [formula, elsewhere, { column_index: 3, ref: "D5", value: 8 }, { column_index: 4, ref: "E5", value: "inline" },
             { column_index: 5, type: "n" }, { column_index: 6, type: "n", style_index: 2 }]
    assert_equal('<row r="5"><c r="B5"><f>A5+1</f><v>2</v></c><c r="C9"><v>7</v></c><c r="D5"><v>8</v></c><c r="E5" t="inlineStr"><is><t>inline</t></is></c><c r="F5"/><c r="G5" s="2"/></row>',
                 write.call(mixed, sst_index: { "other" => 0 }))
  end

  test "a stream writes a Float as Float#to_s gives it" do
    random = Random.new(7)
    floats = [0.0, -0.0, 0.1, -0.1, 0.0001, -0.0001, 0.00009, 0.00011, 0.1 + 0.2, 0.5, 0.05, 0.005, 0.0005, 123.4567, 123.45675, 1.5, 65_535.0, 65_535.9999, 65_536.0,
              1_500_000.0, 655_359_999.9999, 655_360_000.0, -655_360_000.25, 99_999_999_999.9999, -99_999_999_999.9999, 100_000_000_000.0, 100_000_000_000.5, 1e15, 1e16, 1e22, 5e-324, Float::MAX, -Float::MAX]
    2_000.times do
      floats << (random.rand(-(10**15)..(10**15)) / 10_000.0) << random.rand(-1e9..1e9).round(random.rand(1..6)) << (random.rand * (10.0**random.rand(-12..20)))
    end
    io = StringIO.new
    Xlsxrb::Ooxml::WorksheetWriter.new(io).tap { |writer| writer.write_row_values(0, floats) }.finish
    assert_equal(floats.map(&:to_s), io.string.scan(%r{<v>([^<]*)</v>}).flatten)

    row = floats.first(4)
    bytes = Xlsxrb.write do |w|
      w.style(:bold, bold: true)
      w.sheet("S") { |s| [nil, :bold].each { |style| s.row(row, cell_styles: style) } }
    end
    xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }
    assert_equal(row.map(&:to_s) * 2, xml.scan(%r{<v>([^<]*)</v>}).flatten)
  end

  test "a stream gives each row its own styles when the rows share an Array or a name that changes" do
    dates = [Date.new(2026, 4, 1), Time.utc(2026, 4, 1, 12)]
    styled = lambda do |&rows|
      bytes = Xlsxrb.write do |w|
        w.style(:bold, bold: true)
        w.style(:italic, italic: true)
        w.sheet("S", &rows)
      end
      workbook = Xlsxrb.load(StringIO.new(bytes))
      workbook.sheets.first.rows.map do |row|
        row.cells.map do |cell|
          font = workbook.styles.fonts[workbook.styles.cell_formats[cell.style_index || 0].font_id]
          [("b" if font.bold?), ("i" if font.italic?)].join
        end
      end
    end

    assert_equal([["b", "", "i"], ["b", "", "i"], ["i", "", "i"], ["i", "b", "b"], ["b", "", "i"]], styled.call do |s|
      styles = [:bold, nil, "italic"]
      2.times { s.row([1, "x", 2.5], cell_styles: styles) }
      styles[0] = :italic
      s.row([1, "x", 2.5], cell_styles: styles)
      s.row([1, "x", 2.5], cell_styles: %i[italic bold bold])
      s.row([1, "x", 2.5], cell_styles: { 0 => :bold, 2 => :italic })
    end)
    assert_equal([["b"], ["i"]], styled.call do |s|
      name = +"bold"
      s.row([1], cell_styles: [name])
      name.replace("italic")
      s.row([1], cell_styles: [name])
    end)
    assert_equal([%w[b b], %w[b b], %w[b b]], styled.call do |s|
      s.row([1, 2], cell_styles: %i[bold bold])
      s.row(dates, cell_styles: %i[bold bold])
      s.row([1, 2], cell_styles: %i[bold bold])
    end)
  end

  # Returns the style ids of the cells of each row of a sheet that is streamed with five styles, whose ids are 1 to 5.
  def streamed_style_ids(**options, &)
    bytes = Xlsxrb.write(**options) do |w|
      w.style(:bold, bold: true)
      w.style(:italic, italic: true)
      w.style(:under, underline: true)
      w.style(:strike, strike: true)
      w.style(:day, number_format: "dd.mm.")
      w.sheet("S", &)
    end
    xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }
    xml.scan(%r{<row [^>]*>(.*?)</row>}m).flatten.map { |row| row.scan(/<c r="[A-Z]+\d+"([^>]*)>/).flatten.map { |attributes| attributes[/ s="(\d+)"/, 1]&.to_i } }
  end

  test "the formats of the dates of a row are numbered in the order of the cells that have a style" do
    date = Date.new(2026, 4, 1)
    time = Time.utc(2026, 4, 1, 12)
    moment = DateTime.new(2026, 4, 1, 12)
    result = ->(value) { Xlsxrb.formula("A1", cached_value: value) }

    # The format of a date without a style comes after those of the cells that have one.
    assert_equal([[8, 6, 7], [8, 6, 7], [nil, 9]], streamed_style_ids do |s|
      2.times { s.row([date, time, date], cell_styles: [nil, :bold, "italic"]) }
      s.row([1, time])
    end)
    assert_equal([[6, 7, 5, 6, 7, 5]], streamed_style_ids { |s| s.row([date, moment, time, result.call(date), result.call(time), result.call(date)], cell_styles: %i[bold bold day bold bold day]) })
    # The style of the row, and that of the column in a row without one.
    assert_equal([[6, 1, 2, 5], [7, 1, nil, 5]], streamed_style_ids do |s|
      s.column(0, column_style: :under)
      s.row([date, 1, 2, date], row_style: :bold, cell_styles: [nil, nil, :italic, "day"])
      s.row([result.call(date), 1, 2, date], cell_styles: [nil, :bold, nil, :day])
    end)
    # A style that is given as an index has no variant, and the one of a column does not count for a result.
    assert_equal([[1, 1, 1], [1, 6]], streamed_style_ids do |s|
      s.column(0..1, column_style: 1)
      s.row([date, time, result.call(date)], cell_styles: 1)
      s.row([date, result.call(date)])
    end)
  end

  test "a row that raises has given the formats of its dates their numbers" do
    date = Date.new(2026, 4, 1)
    assert_equal([[8, 7, 6]], streamed_style_ids do |s|
      assert_raise(ArgumentError) { s.row([Object.new, date, 1, date], cell_styles: [nil, :under, :bold, :italic]) }
      s.row([date, date, date], cell_styles: %i[bold italic under])
    end)
  end

  test "rows with many sets of styles in turn have their own ones" do
    random = Random.new(5)
    names = [nil, :bold, :italic, "under", "strike", :day]
    # More styles than a stream holds, so that it drops them on the way, and rows that come again.
    sets = Array.new(700) { Array.new(100) { random.rand(6) } }
    rows = sets.flat_map { |ids| [ids, sets[random.rand(700)]] }
    rows << ([3] * 300) << [1] << ([2] * 400)
    written = streamed_style_ids { |s| rows.each { |ids| s.row([1] * ids.size, cell_styles: ids.map { |id| names[id] }) } }
    assert_equal(rows.map { |ids| ids.map { |id| id unless id.zero? } }, written)
  end

  test "the name of a style in a String that changes counts for the rows after the change" do
    assert_equal([[1, 1], [2, 2], [1, 1], [2, 2]], streamed_style_ids do |s|
      %i[cell_styles row_style].each do |keyword|
        name = +"bold"
        s.row([1, "x"], keyword => name)
        name.replace("italic")
        s.row([1, "x"], keyword => name)
      end
    end)
  end

  test "a stream uses the named style of a workbook in the rows after it is defined" do
    bytes = Xlsxrb.write do |w|
      w.style(:bold, bold: true)
      w.sheet("S") do |s|
        2.times { s.row([1], cell_styles: [:bold]) }
        w.cell_style(:bold, bold: true)
        2.times { s.row([1], cell_styles: [:bold]) }
      end
    end
    ids = Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.map { |row| row.cells.first.style_index }
    assert_equal([ids[0], ids[0], ids[3], ids[3]], ids)
    assert_not_equal(ids[0], ids[3])
  end

  test "a stream rejects a style name that is not defined in each row that has it" do
    Xlsxrb.write(StringIO.new) do |w|
      w.style(:bold, bold: true)
      w.sheet("S") do |s|
        name = +"bold"
        s.row([1], cell_styles: [name])
        name.replace("missing")
        2.times { assert_raise(ArgumentError) { s.row([1], cell_styles: [name]) } }
        2.times { assert_raise(ArgumentError) { s.row([1], cell_styles: [:missing]) } }
        name.replace("bold")
        s.row([1], cell_styles: [name])
      end
    end
  end

  test "a style name is looked up by its text, and an index is used as it is" do
    resolve = ->(style, map) { Xlsxrb::Ooxml::WorksheetWriter.allocate.send(:resolve_style_id, style, map) }
    names = { "bold" => 3, "text" => "7", "1" => 5, "" => 4, "none" => 6 }
    { nil => nil, bold: 3, "bold" => 3, text: nil, "text" => nil, 1 => 5, 2 => 2, other: nil, "other" => nil, none: 6, default: 0, "default" => 0 }.each do |style, id|
      assert_equal([style, id], [style, resolve.call(style, names)])
    end
    { nil => nil, 2 => 2, bold: nil, "bold" => nil, default: 0, none: 0, "default" => 0, "none" => 0 }.each do |style, id|
      assert_equal([style, id], [style, resolve.call(style, nil)])
    end
  end

  test "a text that is not in the shared strings is added to them only when they are given" do
    index_of = ->(*arguments) { Xlsxrb::Ooxml::WorksheetWriter.allocate.send(:shared_string_index, *arguments) }
    index = { "a" => 0 }
    texts = ["a"]
    assert_nil(index_of.call("b", index, nil))
    assert_equal([0, 1, 1], [index_of.call("a", index, texts), index_of.call("b", index, texts), index_of.call("b", index, nil)])
    assert_equal([{ "a" => 0, "b" => 1 }, %w[a b]], [index, texts])
  end

  test "a cell is written under its own reference" do
    write = lambda do |row_index, column_index|
      cell = Xlsxrb::Elements::Cell.new(row_index: row_index, column_index: column_index, value: 1)
      sheet = Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 1, cells: [cell])])
      bytes = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [sheet]))
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }[/<c r="([^"]*)"/, 1]
    end
    assert_equal("C2", write.call(1, 2))
    assert_equal("XFD2", write.call(1, 16_383))
    assert_equal("C5", write.call(4, 2))
    assert_raise(ArgumentError) { write.call(1, -1) }
  end
end

class WriterTest < Test::Unit::TestCase
  XSTRING_TEXTS = ["_x0041_", "a\u0001b\uFFFEc", "x_x005f_y", "plain_text", "_x004_", "_X0041_", "tab\there"].freeze

  test "cell text that looks like _xHHHH_ or has characters XML cannot hold reads back as written" do
    files = {}
    files[:stream] = StringIO.new.tap do |io|
      Xlsxrb.write(io) do |w|
        w.style("b", bold: true)
        w.sheet("S") do |s|
          s.row(XSTRING_TEXTS)
          s.row(XSTRING_TEXTS, cell_styles: "b")
          s.row([Xlsxrb.rich_text({ text: "_x0041_\u0002" }, { text: "b", font: { bold: true } })])
        end
      end
    end
    files[:stream_inline] = StringIO.new.tap { |io| Xlsxrb.write(io, shared_strings: false) { |w| w.sheet("S") { |s| s.row(XSTRING_TEXTS) } } }
    built = Xlsxrb.build do |w|
      w.style("b", bold: true)
      w.sheet("S") do |s|
        s.row(XSTRING_TEXTS)
        s.row(XSTRING_TEXTS, cell_styles: "b")
      end
    end
    files[:build] = StringIO.new.tap { |io| Xlsxrb.write(io, built) }
    writer = Xlsxrb::Ooxml::Writer.new
    XSTRING_TEXTS.each_with_index { |text, i| writer.set_cell("#{Xlsxrb::Elements::Cell.calculate_column_letter(i)}1", text) }
    Tempfile.create(["xstring", ".xlsx"]) do |file|
      writer.write(file.path)
      files[:writer] = StringIO.new(File.binread(file.path))
    end

    files.each do |mode, io|
      rows = Xlsxrb.load(StringIO.new(io.string)).sheets.first.rows
      assert_equal(XSTRING_TEXTS, rows[0].cells.map(&:value), mode.to_s)
      assert_equal(XSTRING_TEXTS, rows[1].cells.map(&:value), mode.to_s) if rows[1]
    end
    rich = Xlsxrb.load(StringIO.new(files[:stream].string)).sheets.first.rows[2].cells.first.value
    assert_instance_of(Xlsxrb::Elements::RichText, rich)
    assert_equal("_x0041_\u0002b", rich.to_s)
  end

  test "StreamWriter rejects text longer than a cell holds in strict Excel mode, as build does" do
    longest = "x" * 32_767
    multibyte = [0x3042].pack("U") * 20_000 # 60,000 bytes, 20,000 characters
    too_long = "x" * 32_768
    { plain: {}, styled: { cell_styles: "b" } }.each do |name, opts|
      [true, false].each do |shared_strings|
        write = lambda do |text, strict|
          Xlsxrb.write(StringIO.new, shared_strings: shared_strings, strict_excel_mode: strict) do |w|
            w.style("b", bold: true)
            w.sheet("S") { |s| s.row([text], **opts) }
          end
        end
        assert_nothing_raised("#{name}, shared_strings: #{shared_strings}") do
          write.call(longest, true)
          write.call(multibyte, true)
          write.call(too_long, false)
        end
        error = assert_raise(ArgumentError) { write.call(too_long, true) }
        assert_equal("Cell text length 32768 exceeds Excel limit of 32,767 characters, counted in UTF-16 code units as Excel does (cell A1)", error.message)
      end
    end
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.row([too_long]) } } }
  end

  test "both modes count cell text and sheet names in UTF-16 code units, as Excel does" do
    emoji = [0x1F600].pack("U")
    stream = ->(name, text) { Xlsxrb.write(StringIO.new) { |w| w.sheet(name) { |s| s.row([text]) } } }
    build = ->(name, text) { Xlsxrb.build { |w| w.sheet(name) { |s| s.row([text]) } } }
    { stream: stream, build: build }.each do |mode, write|
      assert_nothing_raised(mode.to_s) { write.call(emoji * 15, emoji * 16_383) }
      text_error = assert_raise(ArgumentError, mode.to_s) { write.call("S", emoji * 16_384) }
      assert_match(/\ACell text length 32768 exceeds/, text_error.message)
      name_error = assert_raise(ArgumentError, mode.to_s) { write.call(emoji * 16, "x") }
      assert_match(/must be <= 31 characters, counted in UTF-16 code units/, name_error.message)
    end
  end

  test "can instantiate Writer" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_not_nil(writer)
  end

  test "can set a cell value" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    assert(true)
  end

  test "generated workbook contains worksheet with cell" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")

    # Verify writer keeps cell values in its internal state.
    cells = writer.cells
    assert_not_nil(cells)
  end

  test "keeps multiple cells in the same row" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("B1", "world")
    writer.set_cell("A1", "hello")

    assert_equal({ "A1" => "hello", "B1" => "world" }, writer.cells)
  end

  test "can generate XLSX file" do
    temp_file = Tempfile.new(["test", ".xlsx"])
    temp_path = temp_file.path
    temp_file.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(temp_path)

    assert(File.exist?(temp_path))
    assert(File.size(temp_path).positive?)

    # Verify ZIP local file header signature (PK\x03\x04)
    file_content = File.read(temp_path, 4)
    assert_equal([0x50, 0x4b, 0x03, 0x04], file_content.bytes[0..3])

    FileUtils.rm_f(temp_path)
  end

  test "rejects invalid cell addresses" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.set_cell("", "v") }
    assert_raise(ArgumentError) { writer.set_cell("1A", "v") }
    assert_raise(ArgumentError) { writer.set_cell("A0", "v") }
    assert_raise(ArgumentError) { writer.set_cell("a1", "v") }
    assert_raise(ArgumentError) { writer.set_cell("XFE1", "v") }
    assert_raise(ArgumentError) { writer.set_cell("A1048577", "v") }
  end

  test "accepts valid boundary cell addresses" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_nothing_raised { writer.set_cell("A1", "v") }
    assert_nothing_raised { writer.set_cell("XFD1048576", "v") }
    assert_nothing_raised { writer.set_cell("Z1", "v") }
    assert_nothing_raised { writer.set_cell("AA1", "v") }
  end

  test "stores numeric values" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 42)
    writer.set_cell("B1", 3.14)

    assert_equal({ "A1" => 42, "B1" => 3.14 }, writer.cells)
  end

  test "stores boolean values" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", true)
    writer.set_cell("B1", false)

    assert_equal({ "A1" => true, "B1" => false }, writer.cells)
  end

  test "stores empty string as a cell value" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "")

    assert_equal({ "A1" => "" }, writer.cells)
  end

  test "orders cells by column index within a row" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("AA1", "third")
    writer.set_cell("B1", "second")
    writer.set_cell("A1", "first")

    assert_equal({ "A1" => "first", "B1" => "second", "AA1" => "third" }, writer.cells)
  end

  test "adds multiple sheets" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Data")
    writer.set_cell("A1", "main", sheet: "Sheet1")
    writer.set_cell("A1", "data", sheet: "Data")

    assert_equal(%w[Sheet1 Data], writer.sheet_order)
    assert_equal({ "A1" => "main" }, writer.cells(sheet: "Sheet1"))
    assert_equal({ "A1" => "data" }, writer.cells(sheet: "Data"))
  end

  test "rejects duplicate sheet names" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.add_sheet("Sheet1") }
  end

  test "rejects unknown sheet in set_cell" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.set_cell("A1", "v", sheet: "NoSuchSheet") }
  end

  test "stores column widths" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_column_width("A", 20)
    writer.set_column_width("C", 15.5)

    assert_equal({ "A" => 20, "C" => 15.5 }, writer.column_widths)
  end

  test "rejects invalid column letter in set_column_width" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.set_column_width("a", 10) }
    assert_raise(ArgumentError) { writer.set_column_width("1", 10) }
    assert_raise(ArgumentError) { writer.set_column_width("", 10) }
  end

  test "stores row height and hidden attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_row_height(1, 25.0)
    writer.set_row_hidden(3)
    writer.set_row_style(5, 0)

    expected = { 1 => { height: 25.0 }, 3 => { hidden: true }, 5 => { style: 0 } }
    assert_equal(expected, writer.row_attributes)
  end

  test "stores merge cell ranges" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.merge("A1:B2")
    writer.merge("C3:D4")

    assert_equal(%w[A1:B2 C3:D4], writer.merged_cells)
  end

  test "rejects invalid merge cell range" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.merge("A1") }
    assert_raise(ArgumentError) { writer.merge("") }
  end

  test "stores hyperlinks" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.hyperlink("A1", "https://example.com")
    writer.hyperlink("B1", "https://github.com")

    assert_equal({ "A1" => { url: "https://example.com" }, "B1" => { url: "https://github.com" } }, writer.hyperlinks)
  end

  test "stores hyperlinks with display tooltip and location" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.hyperlink("A1", "https://example.com", display: "Example Site", tooltip: "Click to visit")
    writer.hyperlink("B1", "https://example.com/page", location: "Sheet2!A1")

    expected = {
      "A1" => { url: "https://example.com", display: "Example Site", tooltip: "Click to visit" },
      "B1" => { url: "https://example.com/page", location: "Sheet2!A1" }
    }
    assert_equal(expected, writer.hyperlinks)
  end

  test "stores internal hyperlink with location only" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.hyperlink("A1", location: "Sheet2!A1")

    assert_equal({ "A1" => { location: "Sheet2!A1" } }, writer.hyperlinks)
  end

  test "hyperlink requires url or location" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.hyperlink("A1") }
  end

  test "adds number formats and assigns to cells" do
    writer = Xlsxrb::Ooxml::Writer.new
    fmt_id = writer.add_number_format("0.00")
    writer.set_cell("A1", 3.14)
    writer.set_cell_format("A1", fmt_id)

    assert_equal(164, fmt_id)

    # Same format code returns same id.
    assert_equal(164, writer.add_number_format("0.00"))

    # Different format gets next id.
    assert_equal(165, writer.add_number_format("#,##0"))
  end

  test "stores Date values" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Date.new(2024, 1, 15))

    assert_equal({ "A1" => Date.new(2024, 1, 15) }, writer.cells)
  end

  test "stores auto filter range" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.set_auto_filter("A1:B10")

    assert_equal("A1:B10", writer.auto_filter)
  end

  test "rejects invalid auto filter range" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.set_auto_filter("A1") }
    assert_raise(ArgumentError) { writer.set_auto_filter("") }
  end

  test "stores core properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.core_property(:title, "My Workbook")
    writer.core_property(:creator, "Test User")
    writer.core_property(:created, "2024-01-15T00:00:00Z")
    writer.core_property(:modified, "2024-01-16T12:00:00Z")

    props = writer.core_properties
    assert_equal("My Workbook", props[:title])
    assert_equal("Test User", props[:creator])
    assert_equal("2024-01-15T00:00:00Z", props[:created])
    assert_equal("2024-01-16T12:00:00Z", props[:modified])
  end

  test "stores app properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.app_property(:application, "Xlsxrb")
    writer.app_property(:app_version, "1.0.0")
    writer.app_property(:heading_pairs, [["Worksheets", 2]])
    writer.app_property(:titles_of_parts, %w[Sheet1 Data])

    props = writer.app_properties
    assert_equal("Xlsxrb", props[:application])
    assert_equal("1.0.0", props[:app_version])
    assert_equal([["Worksheets", 2]], props[:heading_pairs])
    assert_equal(%w[Sheet1 Data], props[:titles_of_parts])
  end

  test "writes all SpreadsheetML extended app properties in docProps/app.xml" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "ok")
    writer.app_property(:app_name, "Xlsxrb")
    writer.app_property(:app_version, "1.5")
    writer.app_property(:document_security, 0)
    writer.app_property(:scale_crop, false)
    writer.app_property(:heading_pairs, [["Worksheets", 1]])
    writer.app_property(:titles_of_parts, ["Sheet1"])
    writer.app_property(:manager, "Alice")
    writer.app_property(:company, "Acme")
    writer.app_property(:links_up_to_date, true)
    writer.app_property(:shared_document, false)
    writer.app_property(:hyperlink_base, "https://example.org/")
    writer.app_property(:hyperlinks_changed, true)

    tmp = Tempfile.new(["xlsxrb-app-props", ".xlsx"])
    tmp.close
    writer.write(tmp.path)

    app_xml = read_xml_from_xlsx(tmp.path, "docProps/app.xml")
    assert_match(%r{<Application>Xlsxrb</Application>}, app_xml)
    assert_match(%r{<AppVersion>1\.5</AppVersion>}, app_xml)
    assert_match(%r{<DocSecurity>0</DocSecurity>}, app_xml)
    assert_match(%r{<ScaleCrop>false</ScaleCrop>}, app_xml)
    assert_match(%r{<Manager>Alice</Manager>}, app_xml)
    assert_match(%r{<Company>Acme</Company>}, app_xml)
    assert_match(%r{<LinksUpToDate>true</LinksUpToDate>}, app_xml)
    assert_match(%r{<SharedDoc>false</SharedDoc>}, app_xml)
    assert_match(%r{<HyperlinkBase>https://example\.org/</HyperlinkBase>}, app_xml)
    assert_match(%r{<HyperlinksChanged>true</HyperlinksChanged>}, app_xml)
  ensure
    tmp&.close!
  end

  test "stores workbook properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_property(:date1904, false)
    writer.set_workbook_property(:default_theme_version, 166_925)

    props = writer.workbook_properties
    assert_equal(false, props[:date1904])
    assert_equal(166_925, props[:default_theme_version])
  end

  test "workbook properties extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_property(:code_name, "ThisWorkbook")
    writer.set_workbook_property(:filter_privacy, true)
    writer.set_workbook_property(:auto_compress_pictures, false)
    writer.set_workbook_property(:backup_file, true)
    writer.set_workbook_property(:show_objects, "placeholders")
    writer.set_workbook_property(:update_links, "never")
    writer.set_workbook_property(:refresh_all_connections, true)
    writer.set_workbook_property(:check_compatibility, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-wbpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/codeName="ThisWorkbook"/, xml)
    assert_match(/filterPrivacy="1"/, xml)
    assert_match(/autoCompressPictures="0"/, xml)
    assert_match(/backupFile="1"/, xml)
    assert_match(/showObjects="placeholders"/, xml)
    assert_match(/updateLinks="never"/, xml)
    assert_match(/refreshAllConnections="1"/, xml)
    assert_match(/checkCompatibility="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores workbook view properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_view(:active_tab, 1)
    writer.set_workbook_view(:first_sheet, 0)

    views = writer.workbook_views
    assert_equal(1, views[:active_tab])
    assert_equal(0, views[:first_sheet])
  end

  test "workbook view extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_view(:show_horizontal_scroll, false)
    writer.set_workbook_view(:show_vertical_scroll, false)
    writer.set_workbook_view(:show_sheet_tabs, false)
    writer.set_workbook_view(:minimized, true)
    writer.set_workbook_view(:x_window, 100)
    writer.set_workbook_view(:y_window, 200)
    writer.set_workbook_view(:window_width, 20_000)
    writer.set_workbook_view(:window_height, 10_000)
    writer.set_workbook_view(:tab_ratio, 800)
    writer.set_workbook_view(:auto_filter_date_grouping, false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-bv", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/showHorizontalScroll="0"/, xml)
    assert_match(/showVerticalScroll="0"/, xml)
    assert_match(/showSheetTabs="0"/, xml)
    assert_match(/minimized="1"/, xml)
    assert_match(/xWindow="100"/, xml)
    assert_match(/yWindow="200"/, xml)
    assert_match(/windowWidth="20000"/, xml)
    assert_match(/windowHeight="10000"/, xml)
    assert_match(/tabRatio="800"/, xml)
    assert_match(/autoFilterDateGrouping="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores calc properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_calc_property(:calc_id, 191_029)
    writer.set_calc_property(:full_calculation_on_load, true)

    props = writer.calculation_properties
    assert_equal(191_029, props[:calc_id])
    assert_equal(true, props[:full_calculation_on_load])
  end

  test "calc properties extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_calc_property(:full_precision, false)
    writer.set_calc_property(:concurrent_calc, false)
    writer.set_calc_property(:concurrent_manual_count, 4)
    writer.set_calc_property(:force_full_calc, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-calc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/fullPrecision="0"/, xml)
    assert_match(/concurrentCalc="0"/, xml)
    assert_match(/concurrentManualCount="4"/, xml)
    assert_match(/forceFullCalc="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sets sheet state" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Hidden")
    writer.add_sheet("VeryHidden")
    writer.set_sheet_state("Hidden", :hidden)
    writer.set_sheet_state("VeryHidden", :very_hidden)

    assert_equal(:visible, writer.sheet_state("Sheet1"))
    assert_equal(:hidden, writer.sheet_state("Hidden"))
    assert_equal(:very_hidden, writer.sheet_state("VeryHidden"))
  end

  test "rejects invalid sheet state" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.set_sheet_state("Sheet1", :invalid) }
    assert_raise(ArgumentError) { writer.set_sheet_state("NoSuch", :hidden) }
  end

  test "stores defined names" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Data")
    writer.add_defined_name("MyRange", "Sheet1!$A$1:$B$10")
    writer.add_defined_name("LocalName", "Data!$C$1", sheet: "Data")
    writer.add_defined_name("HiddenName", "42", hidden: true)
    writer.add_defined_name("Constant", "\"hello\"")

    dns = writer.defined_names
    assert_equal(4, dns.size)
    assert_equal("MyRange", dns[0][:name])
    assert_nil(dns[0][:local_sheet_id])
    assert_equal(false, dns[0][:hidden])
    assert_equal(1, dns[1][:local_sheet_id])
    assert_equal(true, dns[2][:hidden])
    assert_equal("\"hello\"", dns[3][:value])
  end

  test "stores sheet properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_property(:tab_color, "FF0000FF", sheet: "Sheet1")
    writer.set_sheet_property(:summary_below, false, sheet: "Sheet1")
    writer.set_sheet_property(:summary_right, true, sheet: "Sheet1")

    props = writer.sheet_properties(sheet: "Sheet1")
    assert_equal("FF0000FF", props[:tab_color])
    assert_equal(false, props[:summary_below])
    assert_equal(true, props[:summary_right])
  end

  test "sheet_properties defaults to empty" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_equal({}, writer.sheet_properties)
  end

  test "stores sheet format properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_format(:default_row_height, 15.0)
    writer.set_sheet_format(:default_col_width, 10.5)
    writer.set_sheet_format(:base_col_width, 8)

    fmt = writer.sheet_format
    assert_equal(15.0, fmt[:default_row_height])
    assert_equal(10.5, fmt[:default_col_width])
    assert_equal(8, fmt[:base_col_width])
  end

  test "stores row outline level and collapsed" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_row_outline_level(2, 1)
    writer.set_row_collapsed(3)

    attrs = writer.row_attributes
    assert_equal(1, attrs[2][:outline_level])
    assert_equal(true, attrs[3][:collapsed])
  end

  test "row emits thickTop and thickBot" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_row_thick_top(1)
    writer.set_row_thick_bot(1)

    xlsx_tempfile = Tempfile.new(["xlsxrb-thick", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/thickTop="1"/, xml)
    assert_match(/thickBot="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores column attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_column_attribute("B", :hidden, true)
    writer.set_column_attribute("C", :best_fit, true)
    writer.set_column_attribute("D", :outline_level, 2)
    writer.set_column_attribute("D", :collapsed, true)

    ca = writer.column_attributes
    assert_equal(true, ca["B"][:hidden])
    assert_equal(true, ca["C"][:best_fit])
    assert_equal(2, ca["D"][:outline_level])
    assert_equal(true, ca["D"][:collapsed])
  end

  test "stores sheet view properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_view(:show_grid_lines, false)
    writer.set_sheet_view(:zoom_scale, 150)

    sv = writer.sheet_view
    assert_equal(false, sv[:show_grid_lines])
    assert_equal(150, sv[:zoom_scale])
  end

  test "stores freeze pane" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_freeze_pane(row: 1, col: 1)

    fp = writer.freeze_pane
    assert_equal(1, fp[:row])
    assert_equal(1, fp[:column])
  end

  test "stores selection" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_selection("B2", sqref: "B2:C3")

    sel = writer.selection
    assert_equal("B2", sel[:active_cell])
    assert_equal("B2:C3", sel[:sqref])
  end

  test "stores print options" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_print_option(:grid_lines, true)
    writer.set_print_option(:horizontal_centered, true)

    po = writer.print_options
    assert_equal(true, po[:grid_lines])
    assert_equal(true, po[:horizontal_centered])
  end

  test "stores page margins" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_page_margins(left: 0.7, right: 0.7, top: 0.75, bottom: 0.75)

    pm = writer.page_margins
    assert_equal(0.7, pm[:left])
    assert_equal(0.75, pm[:top])
  end

  test "stores page setup" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_page_setup(:orientation, "landscape")
    writer.set_page_setup(:paper_size, 9)

    ps = writer.page_setup
    assert_equal("landscape", ps[:orientation])
    assert_equal(9, ps[:paper_size])
  end

  test "stores header footer" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_header_footer(:odd_header, "&CPage &P")
    writer.set_header_footer(:odd_footer, "&CFooter")

    hf = writer.header_footer
    assert_equal("&CPage &P", hf[:odd_header])
    assert_equal("&CFooter", hf[:odd_footer])
  end

  test "stores row and col breaks" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_row_break(10)
    writer.add_row_break(20)
    writer.add_col_break(5)

    assert_equal([10, 20], writer.row_breaks)
    assert_equal([5], writer.col_breaks)
  end

  test "stores filter columns" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_auto_filter("A1:C10")
    writer.add_filter_column(0, { type: :filters, values: %w[A B] })
    writer.add_filter_column(1, { type: :custom, operator: "greaterThan", value: "100" })

    fc = writer.filter_columns
    assert_equal(:filters, fc[0][:type])
    assert_equal(%w[A B], fc[0][:values])
    assert_equal(:custom, fc[1][:type])
  end

  test "stores sort state" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sort_state("A1:B10", [{ ref: "A1:A10" }, { ref: "B1:B10", descending: true }])

    ss = writer.sort_state
    assert_equal("A1:B10", ss[:ref])
    assert_equal(2, ss[:conditions].size)
    assert_equal(true, ss[:conditions][1][:descending])
  end

  test "stores data validations" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_data_validation("A1:A100", type: "whole", operator: "between",
                                          formula1: "1", formula2: "100",
                                          show_error_message: true, error: "Must be 1-100")
    writer.add_data_validation("B1:B100", type: "list", formula1: '"Yes,No"',
                                          show_input_message: true, prompt: "Choose one")

    dvs = writer.data_validations
    assert_equal(2, dvs.size)
    assert_equal("A1:A100", dvs[0][:sqref])
    assert_equal("whole", dvs[0][:type])
    assert_equal("between", dvs[0][:operator])
    assert_equal("B1:B100", dvs[1][:sqref])
    assert_equal("list", dvs[1][:type])
  end

  test "stores conditional formatting rules" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_conditional_format("A1:A10", type: :cell_is, operator: :greater_than,
                                            formulas: "100", priority: 1, differential_format_id: 0)
    writer.add_conditional_format("B1:B10", type: :color_scale, priority: 2,
                                            color_scale: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              colors: %w[FF0000FF FFFF0000]
                                            })
    writer.add_conditional_format("C1:C10", type: :data_bar, priority: 3,
                                            data_bar: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              color: "FF638EC6"
                                            })
    writer.add_conditional_format("D1:D10", type: :icon_set, priority: 4,
                                            icon_set: {
                                              icon_style: :three_traffic_lights1,
                                              thresholds: [{ type: :percent, value: "0" },
                                                           { type: :percent, value: "33" },
                                                           { type: :percent, value: "67" }]
                                            })

    cfs = writer.conditional_formats
    assert_equal(4, cfs.size)
    assert_equal(:cell_is, cfs[0][:type])
    assert_equal(:greater_than, cfs[0][:operator])
    assert_equal(:color_scale, cfs[1][:type])
    assert_equal(:data_bar, cfs[2][:type])
    assert_equal(:icon_set, cfs[3][:type])
  end

  test "dataBar emits minLength maxLength showValue attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_conditional_format("A1:A10", type: :data_bar, priority: 1,
                                            data_bar: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              color: "FF638EC6",
                                              min_length: 5, max_length: 90, show_value: false
                                            })
    cfs = writer.conditional_formats
    assert_equal(5, cfs[0][:data_bar][:min_length])
    assert_equal(90, cfs[0][:data_bar][:max_length])
    assert_equal(false, cfs[0][:data_bar][:show_value])
  end

  test "iconSet emits reverse and showValue attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_conditional_format("A1:A10", type: :icon_set, priority: 1,
                                            icon_set: {
                                              icon_style: :three_arrows,
                                              thresholds: [{ type: :percent, value: "0" },
                                                           { type: :percent, value: "33" },
                                                           { type: :percent, value: "67" }],
                                              reverse: true, show_value: false
                                            })
    cfs = writer.conditional_formats
    assert_equal(true, cfs[0][:icon_set][:reverse])
    assert_equal(false, cfs[0][:icon_set][:show_value])
  end

  test "add_named_cell_style registers cellStyleXfs and cellStyles" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(bold: true, size: 14, name: "Arial")
    cell_style_format_id = writer.add_named_cell_style(name: "Heading1", font_id: fid, builtin_id: 1)
    assert_equal(1, cell_style_format_id)
  end

  test "cellXf emits specified xfId linkage" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(bold: true, size: 14, name: "Arial")
    base_xf_id = writer.add_named_cell_style(name: "Heading1", font_id: fid, builtin_id: 1)
    cell_xf = writer.add_cell_style(cell_style_format_id: base_xf_id)
    writer.set_cell("A1", "hello")
    writer.set_cell_style("A1", cell_xf)
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<cellXfs[^>]*>/, xml)
    assert_match(/<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores chart with multiple series and axis titles" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_chart(type: :bar,
                     title: "Sales",
                     series: [{ categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$B$1:$B$3", name: "Sheet1!$B$1" },
                              { categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$C$1:$C$3", name: "Sheet1!$C$1" }],
                     legend: { position: "b" },
                     data_labels: { show_value: true, show_category_name: false },
                     category_axis: { title: "Category" },
                     value_axis: { title: "Value" })

    charts = writer.charts
    assert_equal(1, charts.size)
    assert_equal(2, charts[0].series.size)
    assert_equal(:bottom, charts[0].legend.position)
    assert_equal("Category", charts[0].category_axis.title.text)
  end

  test "stores shapes with preset geometry and text" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(preset: "ellipse", text: "Hello", name: "Oval 1",
                     from_col: 1, from_row: 1, to_col: 4, to_row: 6)

    shapes = writer.shapes
    assert_equal(1, shapes.size)
    assert_equal("ellipse", shapes[0][:preset])
    assert_equal("Hello", shapes[0][:text])
    assert_equal("Oval 1", shapes[0][:name])
    assert_equal(1, shapes[0][:from_col])
    assert_equal(4, shapes[0][:to_col])

    writer.add_shape(preset: "roundRect", name: "RR 1")
    assert_equal(2, writer.shapes.size)
  end

  test "stores fonts, fills, borders, and cell styles" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(bold: true, size: 14, name: "Arial", color: "FFFF0000")
    assert_equal(1, fid)

    fill_id = writer.add_fill(pattern_type: "solid", foreground_color: "FF00FF00")
    assert_equal(2, fill_id)

    brd_id = writer.add_border(left: { style: "thin", color: "FF000000" },
                               right: { style: "thin" },
                               top: { style: "thin" },
                               bottom: { style: "thin" })
    assert_equal(1, brd_id)

    style_id = writer.add_cell_style(font_id: fid, fill_id: fill_id, border_id: brd_id)
    assert_equal(1, style_id)

    writer.set_cell("A1", "styled")
    writer.set_cell_style("A1", style_id)
  end

  test "add_font supports extended attributes (strike, underline val, vertAlign, scheme, family)" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(
      bold: true, italic: true, strike: true, size: 12, name: "Calibri",
      color: "FF0000FF", underline: "double", vertical_align: "superscript",
      scheme: "minor", family: 2
    )
    assert_equal(1, fid)

    writer.set_cell("A1", "extended font")
    style_id = writer.add_cell_style(font_id: fid)
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-fontex", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<strike/>}, xml_content)
    assert_match(%r{<u val="double"/>}, xml_content)
    assert_match(%r{<vertAlign val="superscript"/>}, xml_content)
    assert_match(%r{<scheme val="minor"/>}, xml_content)
    assert_match(%r{<family val="2"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_border with diagonal emits diagonal element and border attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      left: { style: "thin" }, right: { style: "thin" },
      top: { style: "thin" }, bottom: { style: "thin" },
      diagonal: { style: "thin", color: "FFFF0000" },
      diagonal_up: true, diagonal_down: true
    )
    assert_equal(1, brd_id)

    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "diag")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-diag", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<border[^>]*diagonalUp="1"/, xml_content)
    assert_match(/<border[^>]*diagonalDown="1"/, xml_content)
    assert_match(/<diagonal style="thin">/, xml_content)
    assert_match(%r{<color rgb="FFFF0000"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_fill with gradient type emits gradientFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(
      gradient: { type: "linear", degree: 90,
                  stops: [{ position: 0, color: "FFFF0000" }, { position: 1, color: "FF0000FF" }] }
    )
    assert_operator(fill_id, :>=, 2) # 0=none, 1=gray125

    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "gradient")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-gradient", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<gradientFill[^>]*type="linear"/, xml_content)
    assert_match(/<gradientFill[^>]*degree="90"/, xml_content)
    assert_match(%r{<stop position="0"><color rgb="FFFF0000"/></stop>}, xml_content)
    assert_match(%r{<stop position="1"><color rgb="FF0000FF"/></stop>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores dxf entries" do
    writer = Xlsxrb::Ooxml::Writer.new
    dxf_id = writer.add_dxf(font: { bold: true, color: "FFFF0000" },
                            fill: { pattern_type: "solid", foreground_color: "FFFFFF00" })
    assert_equal(0, dxf_id)

    dxf_id2 = writer.add_dxf(border: { left: { style: "thin" } })
    assert_equal(1, dxf_id2)
  end

  test "stores tables" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.add_table("A1:B5", columns: %w[Name Age])

    tbls = writer.tables
    assert_equal(1, tbls.size)
    assert_equal("A1:B5", tbls[0][:ref])
    assert_equal(%w[Name Age], tbls[0][:columns])
  end

  test "stores tables with totals row and enhanced columns" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.set_cell("C1", "Tax")
    writer.add_table("A1:C5", columns: [
                       "Item",
                       { name: "Price", totals_row_function: "sum" },
                       { name: "Tax", calculated_column_formula: "[Price]*0.1" }
                     ], totals_row_count: 1, style_info: { name: "TableStyleLight1", show_row_stripes: false })

    tbls = writer.tables
    assert_equal(1, tbls.size)
    assert_equal(1, tbls[0][:totals_row_count])
    assert_equal("TableStyleLight1", tbls[0][:style_info][:name])
  end

  test "add_table with tableColumn extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.add_table("A1:B5", columns: [
                       { name: "Item", totals_row_label: "Total", header_row_differential_format_id: 1 },
                       { name: "Price", totals_row_function: "sum", data_differential_format_id: 2,
                         totals_row_differential_format_id: 3, data_cell_style: "Currency" }
                     ], totals_row_count: 1)
    tbls = writer.tables
    cols = tbls[0][:columns]
    assert_equal("Total", cols[0][:totals_row_label])
    assert_equal(1, cols[0][:header_row_differential_format_id])
    assert_equal(2, cols[1][:data_differential_format_id])
    assert_equal(3, cols[1][:totals_row_differential_format_id])
    assert_equal("Currency", cols[1][:data_cell_style])
  end

  test "emits totalsRowFormula in table column" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.add_table("A1:B5", columns: [
                       "Item",
                       { name: "Price", totals_row_function: "custom",
                         totals_row_formula: "SUBTOTAL(109,[Price])" }
                     ], totals_row_count: 1)

    xlsx_tempfile = Tempfile.new(["xlsxrb-trf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/tables/table1.xml")
    assert_match(%r{<totalsRowFormula>SUBTOTAL\(109,\[Price\]\)</totalsRowFormula>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits explicit totalsRowShown in Ooxml::Writer and WorkbookWriter" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.add_table("A1:B3", columns: %w[Item Price], totals_row_shown: true)

    Tempfile.create(["xlsxrb-trs-w", ".xlsx"]) do |f|
      f.close
      writer.write(f.path)
      xml_content = read_xml_from_xlsx(f.path, "xl/tables/table1.xml")
      assert_match(/totalsRowShown="1"/, xml_content)
    end

    stream_bytes = Xlsxrb.write do |wb|
      wb.sheet("S1") do |s|
        s.row(["Item", "Price", nil, "Item", "Price"])
        s.row(["A", 1])
        s.row(["B", 2])
        s.table("A1:B2", name: "TableZero", columns: %w[Item Price], totals_row_shown: false)
        s.table("D1:E3", name: "TableOne", columns: %w[Item Price], totals_row_shown: true)
      end
    end

    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(stream_bytes)) do |zip|
      assert_match(/totalsRowShown="0"/, zip.read_entry("xl/tables/table1.xml"))
      assert_match(/totalsRowShown="1"/, zip.read_entry("xl/tables/table2.xml"))
    end
  end

  test "enables shared string table mode" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.use_shared_strings!
    writer.set_cell("A1", "hello")
    writer.set_cell("B1", "hello")
    writer.set_cell("C1", "world")

    xlsx_tempfile = Tempfile.new(["xlsxrb-sst", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    assert_equal("hello", cells["A1"])
    assert_equal("hello", cells["B1"])
    assert_equal("world", cells["C1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  # --- Phase 2: Writer unit tests ---

  test "insert_image stores image definition" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", from_col: 1, from_row: 2, to_col: 5, to_row: 8, name: "Test")
    imgs = writer.images
    assert_equal(1, imgs.size)
    assert_equal("Test", imgs[0][:name])
    assert_equal("png", imgs[0][:ext])
    assert_equal(1, imgs[0][:from_col])
    assert_equal(2, imgs[0][:from_row])
  end

  test "insert_image stores description" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Logo", description: "Company logo image")
    imgs = writer.images
    assert_equal(1, imgs.size)
    assert_equal("Logo", imgs[0][:name])
    assert_equal("Company logo image", imgs[0][:description])
  end

  test "insert_image stores title and hidden attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", title: "My tooltip", hidden: true)
    imgs = writer.images
    assert_equal("My tooltip", imgs[0][:title])
    assert_equal(true, imgs[0][:hidden])
  end

  test "emits cNvPr title and hidden on image" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", title: "Tooltip", hidden: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-cnvpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/title="Tooltip"/, drawing_xml)
    assert_match(/hidden="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image emits macro attribute on pic element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", macro: "MyMacro")

    xlsx_tempfile = Tempfile.new(["xlsxrb-macro", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/xdr:pic macro="MyMacro"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with no_change_aspect false omits noChangeAspect" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", no_change_aspect: false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-piclock", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_no_match(/noChangeAspect/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with no_crop emits noCrop on picLocks" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", no_crop: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-piclock", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/noCrop="1"/, drawing_xml)
    assert_match(/noChangeAspect="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with line_color and line_width emits a:ln in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", line_color: "0000FF", line_width: 25_400)

    xlsx_tempfile = Tempfile.new(["xlsxrb-imgln", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with rotation emits a:xfrm rot in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", rotation: 90)

    xlsx_tempfile = Tempfile.new(["xlsxrb-imgrot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_include(drawing_xml, '<xdr:spPr><a:xfrm rot="5400000"/><a:prstGeom prst="rect">')
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with published emits fPublished on xdr:pic" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", published: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-pub", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_include(drawing_xml, '<xdr:twoCellAnchor editAs="oneCell">')
    assert_include(drawing_xml, '<xdr:pic fPublished="1">')
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with src_rect emits a:srcRect in blipFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", src_rect: { top: 10_000, bottom: 20_000, left: 5000, right: 15_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-srcrect", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:srcRect t="10000" b="20000" l="5000" r="15000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with alpha_mod_fix emits a:alphaModFix on blip" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", alpha_mod_fix: 50_000)

    xlsx_tempfile = Tempfile.new(["xlsxrb-alpha", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:blip r:embed="[^"]+"><a:alphaModFix amt="50000"/></a:blip>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart stores chart definition" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_chart(type: :bar, series: [{ categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$B$1:$B$3" }], title: "Sales")
    charts = writer.charts
    assert_equal(1, charts.size)
    assert_equal(:bar, charts[0].type)
    assert_equal("Sales", charts[0].title.text)
  end

  test "add_chart emits custom grouping and barDir" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "a")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Stacked",
                     grouping: "stacked",
                     bar_direction: "bar")
    xlsx_path = File.join(Dir.tmpdir, "chart_grp_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/grouping val="stacked"/, xml)
    assert_match(/barDir val="bar"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart supports area, scatter, doughnut, radar types" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "a")
    %i[area scatter doughnut radar].each { |t| writer.add_chart(type: t, series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }]) }
    xlsx_path = File.join(Dir.tmpdir, "chart_types_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    (1..4).each do |i|
      xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart#{i}.xml")
      assert(xml.include?("<c:"), "chart#{i}.xml should contain chart XML")
    end
    xml1 = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/areaChart/, xml1)
    xml3 = read_xml_from_xlsx(xlsx_path, "xl/charts/chart3.xml")
    assert_match(/doughnutChart/, xml3)
    refute_match(/catAx/, xml3, "doughnut chart should not have axes")
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with edit_as stores editAs attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", edit_as: "absolute")
    imgs = writer.images
    assert_equal("absolute", imgs[0][:edit_as])
  end

  test "add_chart with edit_as stores editAs attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_chart(type: :bar, series: [{ categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$B$1:$B$3" }], title: "Sales", edit_as: "oneCell")
    charts = writer.charts
    assert_equal(:one_cell, charts[0].edit_as)
  end

  test "add_chart with anchor positions stores from/to col/row" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "x")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Positioned",
                     from_column: 2,
                     from_row: 3,
                     to_column: 8,
                     to_row: 18,
                     from_column_offset: 100,
                     from_row_offset: 200,
                     to_column_offset: 300,
                     to_row_offset: 400)
    charts = writer.charts
    assert_equal(2, charts[0].from_column)
    assert_equal(3, charts[0].from_row)
    assert_equal(8, charts[0].to_column)
    assert_equal(18, charts[0].to_row)

    xlsx_path = File.join(Dir.tmpdir, "chart_anchor_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<xdr:from>.*<xdr:col>2</xdr:col>}m, xml)
    assert_match(%r{<xdr:to>.*<xdr:col>8</xdr:col>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with name and description emits cNvPr attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "x")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     name: "Chart 1",
                     description: "A sales chart")
    charts = writer.charts
    assert_equal("Chart 1", charts[0].name)
    assert_equal("A sales chart", charts[0].description)

    xlsx_path = File.join(Dir.tmpdir, "chart_descr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/name="Chart 1"/, xml)
    assert_match(/descr="A sales chart"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with frame_macro emits macro on graphicFrame" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "x")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     frame_macro: "ChartMacro")

    xlsx_tempfile = Tempfile.new(["xlsxrb-gf-macro", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/graphicFrame macro="ChartMacro"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with frame_no_group emits graphicFrameLocks" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "x")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     frame_no_group: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-gflocks", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/graphicFrameLocks noGrp="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with edit_as stores editAs attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(preset: "rect", edit_as: "absolute")
    shapes = writer.shapes
    assert_equal("absolute", shapes[0][:edit_as])
  end

  test "add_shape with description stores descr attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(preset: "rect", description: "A rectangle shape")
    shapes = writer.shapes
    assert_equal("A rectangle shape", shapes[0][:description])

    xlsx_path = File.join(Dir.tmpdir, "shape_descr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/descr="A rectangle shape"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape emits macro and textlink attributes on sp element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", macro: "ShapeMacro", textlink: "$A$1")

    xlsx_tempfile = Tempfile.new(["xlsxrb-shape-macro", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/xdr:sp macro="ShapeMacro" textlink="\$A\$1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with f_locks_text emits fLocksText on xdr:sp" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", f_locks_text: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-spl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_include(drawing_xml, '<xdr:sp fLocksText="1"><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 1"/><xdr:cNvSpPr/></xdr:nvSpPr>')
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with no_grp and no_rot emits spLocks attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", no_grp: true, no_rot: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-spl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/noGrp="1"/, drawing_xml)
    assert_match(/noRot="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with fill_color emits solidFill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", fill_color: "FF0000")

    xlsx_tempfile = Tempfile.new(["xlsxrb-sfill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with fill_alpha emits a:alpha inside a:srgbClr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", fill_color: "FF0000", fill_alpha: 50_000)

    xlsx_tempfile = Tempfile.new(["xlsxrb-fillalpha", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with fill_color_transforms emits tint and shade children" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", fill_color: "FF0000",
                     fill_color_transforms: [{ type: "tint", val: 50_000 }, { type: "shade", val: 80_000 }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-fillxform", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"><a:tint val="50000"/><a:shade val="80000"/></a:srgbClr></a:solidFill>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_color and line_width emits a:ln in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", line_color: "0000FF", line_width: 12_700)

    xlsx_tempfile = Tempfile.new(["xlsxrb-sln", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape normalizes hash-prefixed colors" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", fill_color: "#FFFFC0", line_color: "#FF0000")

    xlsx_tempfile = Tempfile.new(["xlsxrb-shape-color-hash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:srgbClr val="FFFFC0"/>}, drawing_xml)
    assert_match(%r{<a:srgbClr val="FF0000"/>}, drawing_xml)
    assert_not_match(/<a:srgbClr val="#/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text body properties emits bodyPr attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Hello", text_wrap: "square", text_anchor: "ctr", text_vert_overflow: "clip")

    xlsx_tempfile = Tempfile.new(["xlsxrb-sbody", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/wrap="square"/, drawing_xml)
    assert_match(/anchor="ctr"/, drawing_xml)
    assert_match(/vertOverflow="clip"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with rotation emits a:xfrm rot in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", rotation: 90)

    xlsx_tempfile = Tempfile.new(["xlsxrb-srot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_include(drawing_xml, '<xdr:spPr><a:xfrm rot="5400000"/><a:prstGeom prst="rect">')
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with no_fill and no_line emits noFill elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", no_fill: true, no_line: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-snofill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:prstGeom.*<a:noFill/>}, drawing_xml)
    assert_match(%r{<a:ln><a:noFill/></a:ln>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with adjust_values emits a:gd in avLst" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "roundRect",
                     adjust_values: [{ name: "adj", fmla: "val 16667" }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-avlst", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font emits a:rPr with font attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Bold",
                     text_font: { bold: true, italic: true, size: 1400, color: "FF0000", name: "Arial" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-rpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:rPr b="1" i="1" sz="1400">/, drawing_xml)
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>}, drawing_xml)
    assert_match(%r{<a:latin typeface="Arial"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with autofit none emits a:noAutofit" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "No autofit", autofit: "none")

    xlsx_tempfile = Tempfile.new(["xlsxrb-autofit", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr[^>]*><a:noAutofit/></a:bodyPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with autofit shape emits a:spAutoFit" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Shape autofit", autofit: "shape")

    xlsx_tempfile = Tempfile.new(["xlsxrb-autofit", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr[^>]*><a:spAutoFit/></a:bodyPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with autofit normal emits a:normAutofit" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Normal autofit", autofit: "normal")

    xlsx_tempfile = Tempfile.new(["xlsxrb-autofit", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr[^>]*><a:normAutofit/></a:bodyPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with autofit hash normal and fontScale emits attributes on a:normAutofit" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Scaled",
                     autofit: { type: "normal", font_scale: 90_000, ln_spc_reduction: 20_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-autofit", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:normAutofit fontScale="90000" lnSpcReduction="20000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with outer_shadow emits a:effectLst with a:outerShdw" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Shadow",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-shadow", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with outer_shadow alpha emits a:alpha inside shadow color" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Shadow",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000", alpha: 50_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-shdwalpha", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with gradient_fill emits a:gradFill with stops and lin" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Grad",
                     gradient_fill: { stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: "0000FF" }], angle: 5_400_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-grad", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with gradient_fill path emits a:path element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "RadGrad",
                     gradient_fill: { stops: [{ pos: 0, color: "FFFFFF" }, { pos: 100_000, color: "000000" }],
                                      path: "circle", rot_with_shape: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-gradpath", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:gradFill rotWithShape="1">/, drawing_xml)
    assert_match(%r{<a:path path="circle"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with pattern_fill emits a:pattFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Patt",
                     pattern_fill: { preset: "ltDnDiag", foreground_color: "FF0000", background_color: "FFFFFF" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-pattfill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:pattFill prst="ltDnDiag">/, drawing_xml)
    assert_match(%r{<a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>}, drawing_xml)
    assert_match(%r{<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_dash emits a:prstDash in a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Dashed", line_color: "000000", line_dash: "dash")

    xlsx_tempfile = Tempfile.new(["xlsxrb-dash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_custom_dash emits a:custDash with a:ds elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "CustDash",
                     line_color: "000000",
                     line_custom_dash: [{ d: 300_000, sp: 100_000 }, { d: 100_000, sp: 100_000 }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-custdash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:custDash><a:ds d="300000" sp="100000"/><a:ds d="100000" sp="100000"/></a:custDash>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_cap emits cap attribute on a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Cap", line_color: "000000", line_cap: "rnd")

    xlsx_tempfile = Tempfile.new(["xlsxrb-linecap", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:ln cap="rnd">/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_align emits algn attribute on a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Align", line_color: "000000", line_align: "in")

    xlsx_tempfile = Tempfile.new(["xlsxrb-linealign", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:ln algn="in">/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_compound emits cmpd attribute on a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Cmpd", line_color: "000000", line_compound: "dbl")

    xlsx_tempfile = Tempfile.new(["xlsxrb-linecmpd", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:ln cmpd="dbl">/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_join round emits a:round inside a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "RJ", line_color: "000000", line_join: :round)

    xlsx_tempfile = Tempfile.new(["xlsxrb-linejoin", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:ln>.*<a:round/>.*</a:ln>}m, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with line_miter_limit emits lim attribute on a:miter" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "ML", line_color: "000000", line_join: "miter", line_miter_limit: 800_000)

    xlsx_tempfile = Tempfile.new(["xlsxrb-miterlim", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:miter lim="800000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with head_end and tail_end emits arrow elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Arrow",
                     line_color: "000000",
                     head_end: { type: "triangle", w: "med", len: "med" },
                     tail_end: { type: "stealth", w: "lg", len: "lg" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-arrow", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:headEnd type="triangle" w="med" len="med"/>}, drawing_xml)
    assert_match(%r{<a:tailEnd type="stealth" w="lg" len="lg"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image with clientData attrs stores locks_with_sheet and prints_with_sheet" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", locks_with_sheet: false, prints_with_sheet: false)
    imgs = writer.images
    assert_equal(false, imgs[0][:locks_with_sheet])
    assert_equal(false, imgs[0][:prints_with_sheet])
  end

  test "insert_image with anchor offsets stores col/row offsets" do
    writer = Xlsxrb::Ooxml::Writer.new
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1",
                             from_col: 1, from_row: 2, to_col: 5, to_row: 8,
                             from_col_off: 100_000, from_row_off: 200_000,
                             to_col_off: 300_000, to_row_off: 400_000)
    imgs = writer.images
    assert_equal(100_000, imgs[0][:from_col_off])
    assert_equal(200_000, imgs[0][:from_row_off])
    assert_equal(300_000, imgs[0][:to_col_off])
    assert_equal(400_000, imgs[0][:to_row_off])
  end

  test "add_comment stores comment definition" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_comment("A1", "Note text", author: "Tester")
    writer.add_comment("B2", "Second note")
    comments = writer.comments
    assert_equal(2, comments.size)
    assert_equal("A1", comments[0][:ref])
    assert_equal("Note text", comments[0][:text])
    assert_equal("Tester", comments[0][:author])
    assert_equal("Author", comments[1][:author])
  end

  test "add_comment stores rich text comment" do
    writer = Xlsxrb::Ooxml::Writer.new
    rt = Xlsxrb.rich_text(
      { text: "Bold", font: { bold: true, size: 9, name: "Calibri" } },
      { text: " normal" }
    )
    writer.add_comment("A1", rt, author: "Tester")
    comments = writer.comments
    assert_equal(1, comments.size)
    assert_instance_of(Xlsxrb::Elements::RichText, comments[0][:text])
    assert_equal("Bold normal", comments[0][:text].to_s)
  end

  test "add_pivot_table stores pivot table definition" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           destination: "E1:F4")
    pivots = writer.pivot_tables
    assert_equal(1, pivots.size)
    assert_equal([0], pivots[0].row_fields)
    assert_equal("Sheet1!A1:C4", pivots[0].source_ref)
  end

  test "add_pivot_table with column_fields, field_names, and items" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           column_fields: [1],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           items: { 0 => %w[A B C], 1 => %w[East West] })
    pivots = writer.pivot_tables
    assert_equal(1, pivots.size)
    assert_equal([0], pivots[0].row_fields)
    assert_equal([1], pivots[0].column_fields)
    assert_equal(%w[Category Region Amount], pivots[0].field_names)
    assert_equal([%w[A B C], %w[East West], []], pivots[0].cache.fields.map(&:shared_items))
  end

  test "add_pivot_table with extended attributes (dataCaption, dataOnRows, grandTotals, compact, outline, showHeaders)" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           data_caption: "Custom Caption",
                           data_on_rows: true,
                           row_grand_totals: false,
                           column_grand_totals: false,
                           compact: false,
                           outline: false,
                           show_headers: false)
    pivots = writer.pivot_tables
    assert_equal(1, pivots.size)
    assert_equal("Custom Caption", pivots[0].data_caption)
    assert_equal(true, pivots[0].data_on_rows?)
    assert_equal(false, pivots[0].row_grand_totals?)
    assert_equal(false, pivots[0].column_grand_totals?)
    assert_equal(false, pivots[0].compact?)
    assert_equal(false, pivots[0].outline?)
    assert_equal(false, pivots[0].show_headers?)
  end

  test "add_pivot_table with grandTotalCaption, errorCaption, missingCaption, tag, version attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum", subtotal: :sum }],
                           grand_total_caption: "Grand Total",
                           error_caption: "#N/A",
                           show_error: true,
                           missing_caption: "(blank)",
                           show_missing: false,
                           tag: "custom-tag",
                           indent: 2,
                           published: true,
                           created_version: 6,
                           updated_version: 8,
                           min_refreshable_version: 3)
    pivots = writer.pivot_tables
    assert_equal("Grand Total", pivots[0].grand_total_caption)
    assert_equal("#N/A", pivots[0].error_caption)
    assert_equal(true, pivots[0].show_error?)
    assert_equal("(blank)", pivots[0].missing_caption)
    assert_equal(false, pivots[0].show_missing?)
    assert_equal("custom-tag", pivots[0].tag)
    assert_equal(2, pivots[0].indent)
    assert_equal(true, pivots[0].published?)
    assert_equal(6, pivots[0].created_version)
    assert_equal(8, pivots[0].updated_version)
    assert_equal(3, pivots[0].min_refreshable_version)
  end

  test "add_pivot_table with applyXxxFormats attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           apply_number_formats: true,
                           apply_border_formats: true,
                           apply_font_formats: false,
                           apply_pattern_formats: false,
                           apply_alignment_formats: false,
                           apply_width_height_formats: false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-pivot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/applyNumberFormats="1"/, xml_content)
    assert_match(/applyBorderFormats="1"/, xml_content)
    assert_match(/applyFontFormats="0"/, xml_content)
    assert_match(/applyPatternFormats="0"/, xml_content)
    assert_match(/applyAlignmentFormats="0"/, xml_content)
    assert_match(/applyWidthHeightFormats="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_pivot_table with source_name stores worksheetSource name" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           source_name: "MyNamedRange")
    pivots = writer.pivot_tables
    assert_equal(1, pivots.size)
    assert_equal("MyNamedRange", pivots[0].cache.source_name)
  end

  test "add_pivot_table with dataField showDataAs, baseField, baseItem, numFmtId" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "% of Total", subtotal: :sum,
                                           show_data_as: "percentOfTotal", base_field: 0, base_item: 0, number_format_id: 10 }])
    pivots = writer.pivot_tables
    df = pivots[0].data_fields[0]
    assert_equal(:percent_of_total, df.show_data_as)
    assert_equal(0, df.base_field)
    assert_equal(0, df.base_item)
    assert_equal(10, df.number_format_id)
  end

  test "add_pivot_table with style_info emits pivotTableStyleInfo" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum", subtotal: :sum }],
                           style_info: { name: "PivotStyleLight16",
                                         show_row_headers: true,
                                         show_column_headers: true,
                                         show_row_stripes: false,
                                         show_column_stripes: false,
                                         show_last_column: true })
    pivots = writer.pivot_tables
    psi = pivots[0].style_info
    assert_equal(["PivotStyleLight16", true, false], [psi.name, psi.show_row_headers?, psi.show_row_stripes?])
  end

  test "add_external_link stores external link definition" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_external_link(target: "Book2.xlsx", sheet_names: %w[Sheet1 Sheet2])
    els = writer.external_links
    assert_equal(1, els.size)
    assert_equal("Book2.xlsx", els[0][:target])
    assert_equal(%w[Sheet1 Sheet2], els[0][:sheet_names])
  end

  test "preserve_macros flag" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_false(writer.preserve_macros?)
    writer.preserve_macros!
    assert_true(writer.preserve_macros?)
  end

  test "add_raw_entry includes entry in output" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-raw", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_raw_entry("custom/data.txt", "test content")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    data = reader.raw_entry("custom/data.txt")
    assert_equal("test content", data)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "insert_image on unknown sheet raises" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.insert_image("data", sheet: "Nonexistent") }
  end

  test "add_comment on unknown address raises" do
    writer = Xlsxrb::Ooxml::Writer.new
    assert_raise(ArgumentError) { writer.add_comment("ZZZ", "text") }
  end

  test "set_sheet_protection stores protection settings" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_protection(sheet: "Sheet1", password: "CF1A", allow_objects: false, allow_scenarios: false)
    prot = writer.sheet_protection(sheet: "Sheet1")
    assert_equal("CF1A", prot[:password])
    assert_equal(false, prot[:allow_objects])
    assert_equal(false, prot[:allow_scenarios])
  end

  test "write emits ECMA-376 inverted XML attributes for allow_* sheet protection flags" do
    opts = {
      sheet: true,
      allow_objects: false, allow_scenarios: false,
      allow_select_locked_cells: false, allow_select_unlocked_cells: false,
      allow_format_cells: true, allow_format_columns: true, allow_format_rows: true,
      allow_insert_columns: true, allow_insert_rows: true, allow_insert_hyperlinks: true,
      allow_delete_columns: true, allow_delete_rows: true,
      allow_sort: true, allow_auto_filter: true, allow_pivot_tables: true
    }

    build_wb = Xlsxrb.build do |b|
      b.sheet("S") do |s|
        s.sheet_protection(**opts)
        s.row([1])
      end
    end
    build_io = StringIO.new
    Xlsxrb.write(build_io, build_wb)

    stream_io = StringIO.new
    Xlsxrb.write(stream_io) do |w|
      w.sheet("S") do |s|
        s.sheet_protection(**opts)
        s.row([1])
      end
    end

    [build_io.string, stream_io.string].each do |bytes|
      sheet_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)["xl/worksheets/sheet1.xml"]
      %w[
        sheet="1" objects="1" scenarios="1" selectLockedCells="1" selectUnlockedCells="1"
        formatCells="0" formatColumns="0" formatRows="0" insertColumns="0" insertRows="0"
        insertHyperlinks="0" deleteColumns="0" deleteRows="0" sort="0" autoFilter="0" pivotTables="0"
      ].each do |attr_pair|
        assert_includes(sheet_xml, attr_pair)
      end
    end
  end

  test "copy_entries_from preserves extra parts in round-trip" do
    source_tempfile = Tempfile.new(["xlsxrb-source", ".xlsx"])
    source_path = source_tempfile.path
    source_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "original")
    writer.add_raw_entry("customXml/item1.xml", "<root>custom</root>")
    writer.write(source_path)

    # Copy entries into a new writer.
    writer2 = Xlsxrb::Ooxml::Writer.new
    writer2.copy_entries_from(source_path)
    writer2.set_cell("A1", "modified")

    output_tempfile = Tempfile.new(["xlsxrb-output", ".xlsx"])
    output_path = output_tempfile.path
    output_tempfile.close
    writer2.write(output_path)

    reader = Xlsxrb::Ooxml::Reader.new(output_path)
    # Generated cell overrides copied cell.
    cells = reader.cells
    assert_equal("modified", cells["A1"])
    # Custom XML part preserved.
    assert_equal("<root>custom</root>", reader.raw_entry("customXml/item1.xml"))
  ensure
    File.delete(source_path) if source_path && File.exist?(source_path)
    File.delete(output_path) if output_path && File.exist?(output_path)
  end

  test "set_workbook_protection stores protection settings" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_protection(lock_structure: true, lock_windows: false)
    prot = writer.workbook_protection
    assert_equal(true, prot[:lock_structure])
    assert_equal(false, prot[:lock_windows])
  end

  test "set_workbook_protection with lockRevision and revision algorithm attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_protection(
      lock_structure: true,
      lock_revision: true,
      revisions_algorithm_name: "SHA-512",
      revisions_hash_value: "abc123",
      revisions_salt_value: "salt456",
      revisions_spin_count: 100_000
    )
    prot = writer.workbook_protection
    assert_equal(true, prot[:lock_revision])
    assert_equal("SHA-512", prot[:revisions_algorithm_name])
    assert_equal("abc123", prot[:revisions_hash_value])
    assert_equal("salt456", prot[:revisions_salt_value])
    assert_equal(100_000, prot[:revisions_spin_count])
  end

  test "add_cell_style with protection emits protection element" do
    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(protection: { locked: false, hidden: true })
    assert_equal(1, style_id)

    writer.set_cell("A1", "protected")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-prot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/applyProtection="1"/, xml_content)
    assert_match(%r{<protection[^/>]*locked="0"}, xml_content)
    assert_match(%r{<protection[^/>]*hidden="1"}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_font with theme color and tint emits theme color attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(size: 11, name: "Calibri", theme: 1, tint: -0.25)
    assert_equal(1, fid)

    style_id = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "theme color")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-theme", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<color[^/>]*theme="1"}, xml_content)
    assert_match(%r{<color[^/>]*tint="-0.25"}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_font with indexed color emits indexed color attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(size: 11, name: "Calibri", indexed: 10)
    assert_equal(1, fid)

    style_id = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "indexed color")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-indexed", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<color indexed="10"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_fill with theme colors emits theme color attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(pattern_type: "solid", foreground_color_theme: 4, foreground_color_tint: 0.6)
    assert_operator(fill_id, :>=, 2)

    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "theme fill")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-themefill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<fgColor[^/>]*theme="4"}, xml_content)
    assert_match(%r{<fgColor[^/>]*tint="0.6"}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_fill with auto color emits auto attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(pattern_type: "solid", foreground_color_auto: true, background_color_auto: true)
    assert_operator(fill_id, :>=, 2)

    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "auto fill")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-autofill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<fgColor auto="1"/>}, xml_content)
    assert_match(%r{<bgColor auto="1"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_border with theme color emits theme color attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(left: { style: "thin", theme: 1, tint: -0.25 })
    assert_equal(1, brd_id)

    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "border theme")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-brdtheme", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<left style="thin">/, xml_content)
    assert_match(%r{<color[^/>]*theme="1"}, xml_content)
    assert_match(%r{<color[^/>]*tint="-0.25"}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "rich text value stored and retrievable" do
    writer = Xlsxrb::Ooxml::Writer.new
    rt = Xlsxrb.rich_text(
      { text: "Bold", font: { bold: true } },
      { text: " Normal" }
    )
    writer.set_cell("A1", rt)
    assert_equal(rt, writer.cells["A1"])
    assert_equal("Bold Normal", rt.to_s)
  end

  test "shared formula attributes stored" do
    writer = Xlsxrb::Ooxml::Writer.new
    sf = Xlsxrb::Elements::Formula.new(expression: "A1+1", type: :shared, ref: "B1:B10", shared_index: 0, cached_value: "2")
    writer.set_cell("B1", sf)
    result = writer.cells["B1"]
    assert_equal(:shared, result.type)
    assert_equal(0, result.shared_index)
    assert_equal("B1:B10", result.ref)
  end

  test "array formula attributes stored" do
    writer = Xlsxrb::Ooxml::Writer.new
    af = Xlsxrb::Elements::Formula.new(expression: "{SUM(A1:A3*B1:B3)}", type: :array, ref: "C1")
    writer.set_cell("C1", af)
    result = writer.cells["C1"]
    assert_equal(:array, result.type)
    assert_equal("C1", result.ref)
  end

  test "formula calculate_always emits ca attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "NOW()", cached_value: "45000", calculate_always: true))

    xlsx_tempfile = Tempfile.new(["xlsxrb-ca", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/ca="1"/, sheet_xml)
    assert_match(%r{<f ca="1">NOW\(\)</f>}, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "formula aca emits aca attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B10)", type: :array, ref: "A1", always_calculate_array: true))

    xlsx_tempfile = Tempfile.new(["xlsxrb-aca", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/aca="1"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "formula bx emits bx attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B10)", assign_to_name: true))

    xlsx_tempfile = Tempfile.new(["xlsxrb-bx", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/bx="1"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "formula dataTable type emits dt2D dtr r1 r2 attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(
                            expression: "", type: :data_table,
                            data_table_2d: true, data_table_row: true, data_table_ref1: "A$1", data_table_ref2: "$A1"
                          ))

    xlsx_tempfile = Tempfile.new(["xlsxrb-dt", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/t="dataTable"/, sheet_xml)
    assert_match(/dt2D="1"/, sheet_xml)
    assert_match(/dtr="1"/, sheet_xml)
    assert_match(/r1="A\$1"/, sheet_xml)
    assert_match(/r2="\$A1"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "set_cell_phonetic emits ph attribute on cell" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_cell_phonetic("A1")

    xlsx_tempfile = Tempfile.new(["xlsxrb-ph", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/ph="1"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_cell_style with alignment stores alignment attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(
      alignment: { horizontal: "center", vertical: "top", wrap_text: true, text_rotation: 45,
                   indent: 2, shrink_to_fit: true }
    )
    assert_equal(1, style_id)

    writer.set_cell("A1", "aligned")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-alignment", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    # Verify alignment element is emitted in styles.xml
    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/applyAlignment="1"/, xml_content)
    assert_match(%r{<alignment[^/>]*horizontal="center"}, xml_content)
    assert_match(%r{<alignment[^/>]*vertical="top"}, xml_content)
    assert_match(%r{<alignment[^/>]*wrapText="1"}, xml_content)
    assert_match(%r{<alignment[^/>]*textRotation="45"}, xml_content)
    assert_match(%r{<alignment[^/>]*indent="2"}, xml_content)
    assert_match(%r{<alignment[^/>]*shrinkToFit="1"}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_cell_style with partial alignment only emits specified attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(alignment: { horizontal: "left" })
    assert_equal(1, style_id)

    writer.set_cell("A1", "left")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-alignment", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<alignment horizontal="left"/>}, xml_content)
    assert_no_match(/wrapText/, xml_content)
    assert_no_match(/textRotation/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores expanded conditional formatting rule types" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_conditional_format("A1:A10", type: :above_average, priority: 1,
                                            above_average: false, equal_average: true, differential_format_id: 0)
    writer.add_conditional_format("B1:B10", type: :top10, priority: 2,
                                            rank: 5, percent: true, bottom: true, differential_format_id: 0)
    writer.add_conditional_format("C1:C10", type: :duplicate_values, priority: 3, differential_format_id: 0)
    writer.add_conditional_format("D1:D10", type: :contains_text, priority: 4, operator: :contains_text,
                                            text: "hello", formulas: 'NOT(ISERROR(SEARCH("hello",D1)))',
                                            differential_format_id: 0)
    writer.add_conditional_format("E1:E10", type: :begins_with, priority: 5, operator: :begins_with,
                                            text: "foo", formulas: 'LEFT(E1,3)="foo"',
                                            differential_format_id: 0)
    writer.add_conditional_format("F1:F10", type: :ends_with, priority: 6, operator: :ends_with,
                                            text: "bar", formulas: 'RIGHT(F1,3)="bar"',
                                            differential_format_id: 0)

    cfs = writer.conditional_formats
    assert_equal(6, cfs.size)
    assert_equal(:above_average, cfs[0][:type])
    assert_equal(false, cfs[0][:above_average])
    assert_equal(true, cfs[0][:equal_average])
    assert_equal(:top10, cfs[1][:type])
    assert_equal(5, cfs[1][:rank])
    assert_equal(true, cfs[1][:percent])
    assert_equal(true, cfs[1][:bottom])
    assert_equal(:duplicate_values, cfs[2][:type])
    assert_equal(:contains_text, cfs[3][:type])
    assert_equal("hello", cfs[3][:text])
    assert_equal(:begins_with, cfs[4][:type])
    assert_equal(:ends_with, cfs[5][:type])
  end

  test "rich text emits extended font attributes in XML" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    rt = Xlsxrb.rich_text(
      { text: "Strike", font: { strike: true, name: "Arial", size: 11 } },
      { text: "Double", font: { underline: :double, name: "Arial", size: 11 } },
      { text: "Super", font: { vertical_align: :superscript, name: "Arial", size: 11 } },
      { text: "Theme", font: { color: { theme: 1, tint: 0.5 }, name: "Calibri", size: 11, family: 2, scheme: :minor } }
    )
    writer.set_cell("A1", rt)
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/sharedStrings.xml")
    assert_match(%r{<strike/>}, xml)
    assert_match(%r{<u val="double"/>}, xml)
    assert_match(%r{<vertAlign val="superscript"/>}, xml)
    assert_match(/<color[^>]*theme="1"/, xml)
    assert_match(/<color[^>]*tint="0.5"/, xml)
    assert_match(%r{<family val="2"/>}, xml)
    assert_match(%r{<scheme val="minor"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "rich text writes each on/off property of a run, with val 0 when it is false" do
    font = { bold: false, italic: true, strike: false, outline: true, shadow: false, condense: true, extend: false }
    rt = Xlsxrb.rich_text({ text: "flags", font: font }, { text: "plain", font: { bold: nil, size: 11 } })
    expected = '<r><rPr><b val="0"/><i/><strike val="0"/><outline/><shadow val="0"/><condense/><extend val="0"/></rPr><t>flags</t></r>' \
               '<r><rPr><sz val="11"/></rPr><t>plain</t></r>'

    Tempfile.create(["xlsxrb-test", ".xlsx"]) do |file|
      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", rt)
      writer.write(file.path)
      assert_include(read_xml_from_xlsx(file.path, "xl/sharedStrings.xml"), expected)

      runs = Xlsxrb::Ooxml::Reader.new(file.path).cells.fetch("A1").runs
      assert_equal(Xlsxrb::Elements::Font.new(**font), runs[0].font)
    end

    populate = ->(w) { w.sheet("S") { |s| s.row([rt]) } }
    shared = Xlsxrb.write(Xlsxrb.build(&populate))
    assert_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(shared)) { |zip| zip.read_entry("xl/sharedStrings.xml") }, expected)
    inline = Xlsxrb.write(shared_strings: false, &populate)
    assert_include(Xlsxrb::Ooxml::ZipReader.open(StringIO.new(inline)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }, expected)
    [shared, inline, Xlsxrb.write(shared_strings: true, &populate)].each do |bytes|
      assert_empty(ExcelRules.check(bytes).map(&:to_s))
      assert_equal(Xlsxrb::Elements::Font.new(**font), Xlsxrb.load(StringIO.new(bytes)).sheet(0)["A1"].value.runs[0].font)
    end
  end

  test "Ooxml::Reader reads the fonts of inline rich text runs as the fonts that were written" do
    fonts = [
      { bold: true, underline: :double, vertical_align: :subscript, size: 9.5, color: { theme: 3, tint: -0.25 }, name: "Arial", family: 2, scheme: :minor },
      { color: { theme: 1 } }, { color: { indexed: 10 } }, { color: "00FF00" }, { underline: :single }
    ]
    rt = Xlsxrb.rich_text(*fonts.map { |font| ["t", font] })
    Tempfile.create(["xlsxrb-test", ".xlsx"]) do |file|
      Xlsxrb.write(file.path, shared_strings: false) { |w| w.sheet("S") { |s| s.row([rt]) } }
      runs = Xlsxrb::Ooxml::Reader.new(file.path).cells.fetch("A1").runs
      assert_equal(fonts.map { |font| Xlsxrb::Elements::Font.new(**font) }, runs.map(&:font))
    end
  end

  test "CF colorScale and dataBar emit theme/indexed colors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 50)
    writer.add_conditional_format("A1:A10", type: :color_scale, priority: 1,
                                            color_scale: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              colors: [{ theme: 4, tint: -0.25 }, { theme: 9 }]
                                            })
    writer.add_conditional_format("B1:B10", type: :data_bar, priority: 2,
                                            data_bar: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              color: { indexed: 10 }
                                            })
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<color theme="4" tint="-0.25"/>}, xml)
    assert_match(%r{<color theme="9"/>}, xml)
    assert_match(%r{<color indexed="10"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "gradient fill stops emit theme/indexed colors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(gradient: {
                                degree: 90,
                                stops: [{ position: 0, theme: 4, tint: -0.5 }, { position: 1, indexed: 12 }]
                              })
    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "themed gradient")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<stop position="0"><color theme="4" tint="-0.5"/></stop>}, xml)
    assert_match(%r{<stop position="1"><color indexed="12"/></stop>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "stores complete set of CF rule types" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_conditional_format("A1:A10", type: :expression, priority: 1,
                                            formulas: "MOD(ROW(),2)=0", differential_format_id: 0)
    writer.add_conditional_format("B1:B10", type: :unique_values, priority: 2, differential_format_id: 0)
    writer.add_conditional_format("C1:C10", type: :not_contains_text, priority: 3, operator: :not_contains,
                                            text: "bad", formulas: 'ISERROR(SEARCH("bad",C1))',
                                            differential_format_id: 0)
    writer.add_conditional_format("D1:D10", type: :contains_blanks, priority: 4,
                                            formulas: "LEN(TRIM(D1))=0", differential_format_id: 0)
    writer.add_conditional_format("E1:E10", type: :not_contains_blanks, priority: 5,
                                            formulas: "LEN(TRIM(E1))>0", differential_format_id: 0)
    writer.add_conditional_format("F1:F10", type: :time_period, priority: 6,
                                            time_period: :last_week,
                                            formulas: "AND(TODAY()-7<=F1,F1<=TODAY())",
                                            differential_format_id: 0)

    cfs = writer.conditional_formats
    assert_equal(6, cfs.size)
    assert_equal(:expression, cfs[0][:type])
    assert_equal(:unique_values, cfs[1][:type])
    assert_equal(:not_contains_text, cfs[2][:type])
    assert_equal("bad", cfs[2][:text])
    assert_equal(:contains_blanks, cfs[3][:type])
    assert_equal(:not_contains_blanks, cfs[4][:type])
    assert_equal(:time_period, cfs[5][:type])
    assert_equal(:last_week, cfs[5][:time_period])
  end

  test "DXF emits alignment and protection elements" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_dxf(
      font: { bold: true, color: "FFFF0000" },
      number_format: { number_format_id: 164, format_code: "#,##0.00" },
      alignment: { horizontal: "center", wrap_text: true },
      protection: { locked: false, hidden: true }
    )
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<dxf>/, xml)
    assert_match(%r{<alignment horizontal="center" wrapText="1"/>}, xml)
    assert_match(%r{<protection locked="0" hidden="1"/>}, xml)
    assert_match(%r{<numFmt numFmtId="164" formatCode="#,##0.00"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes error cell values with t=e" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::CellError.new(code: "#N/A"))
    writer.set_cell("B1", Xlsxrb::Elements::CellError.new(code: "#DIV/0!"))
    writer.set_cell("C1", Xlsxrb::Elements::CellError.new(code: "#VALUE!"))
    writer.set_cell("D1", Xlsxrb::Elements::CellError.new(code: "#REF!"))
    writer.set_cell("E1", Xlsxrb::Elements::CellError.new(code: "#NAME?"))
    writer.set_cell("F1", Xlsxrb::Elements::CellError.new(code: "#NUM!"))
    writer.set_cell("G1", Xlsxrb::Elements::CellError.new(code: "#NULL!"))
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<c r="A1" t="e"><v>#N/A</v></c>}, xml)
    assert_match(%r{<c r="B1" t="e"><v>#DIV/0!</v></c>}, xml)
    assert_match(%r{<c r="C1" t="e"><v>#VALUE!</v></c>}, xml)
    assert_match(%r{<c r="D1" t="e"><v>#REF!</v></c>}, xml)
    assert_match(%r{<c r="E1" t="e"><v>#NAME\?</v></c>}, xml)
    assert_match(%r{<c r="F1" t="e"><v>#NUM!</v></c>}, xml)
    assert_match(%r{<c r="G1" t="e"><v>#NULL!</v></c>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes extended core properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.core_property(:title, "My Title")
    writer.core_property(:subject, "My Subject")
    writer.core_property(:creator, "Alice")
    writer.core_property(:keywords, "ruby, xlsx")
    writer.core_property(:description, "A test document")
    writer.core_property(:last_modified_by, "Bob")
    writer.core_property(:revision, "3")
    writer.core_property(:category, "Reports")
    writer.core_property(:content_status, "Draft")
    writer.core_property(:language, "en-US")
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "docProps/core.xml")
    assert_match(%r{<dc:title>My Title</dc:title>}, xml)
    assert_match(%r{<dc:subject>My Subject</dc:subject>}, xml)
    assert_match(%r{<dc:creator>Alice</dc:creator>}, xml)
    assert_match(%r{<cp:keywords>ruby, xlsx</cp:keywords>}, xml)
    assert_match(%r{<dc:description>A test document</dc:description>}, xml)
    assert_match(%r{<cp:lastModifiedBy>Bob</cp:lastModifiedBy>}, xml)
    assert_match(%r{<cp:revision>3</cp:revision>}, xml)
    assert_match(%r{<cp:category>Reports</cp:category>}, xml)
    assert_match(%r{<cp:contentStatus>Draft</cp:contentStatus>}, xml)
    assert_match(%r{<dc:language>en-US</dc:language>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes split pane with xSplit and ySplit in twips" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_split_pane(x_split: 120, y_split: 90, top_left_cell: "C4")
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<pane xSplit="2400" ySplit="1800" topLeftCell="C4" activePane="bottomRight"/>}, xml)
    assert_no_match(/state="frozen"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes colorFilter and iconFilter in autoFilter" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Header1")
    writer.set_cell("B1", "Header2")
    writer.set_auto_filter("A1:B10")
    writer.add_filter_column(0, { type: :color_filter, differential_format_id: 0 })
    writer.add_filter_column(1, { type: :icon_filter, icon_set: "3Arrows", icon_id: 1 })
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<colorFilter dxfId="0"/>}, xml)
    assert_match(%r{<iconFilter iconSet="3Arrows" iconId="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes colorFilter with cellColor=false for font color filter" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Header")
    writer.set_auto_filter("A1:A10")
    writer.add_filter_column(0, { type: :color_filter, differential_format_id: 1, cell_color: false })
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<colorFilter dxfId="1" cellColor="0"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes Time values as fractional serial numbers with datetime format" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    t = Time.utc(2024, 3, 15, 14, 30, 0)
    writer.set_cell("A1", t)
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    # Serial for 2024-03-15 = 45366, plus 14:30:00 = 14*3600+30*60 = 52200 / 86400 = 0.604166...
    assert_match(/<v>45366\.604166/, xml)

    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/yyyy\\-mm\\-dd\\ hh:mm:ss/, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "set_print_area creates _xlnm.Print_Area defined name" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_print_area("A1:D20")

    dns = writer.defined_names
    assert_equal(1, dns.size)
    assert_equal("_xlnm.Print_Area", dns[0][:name])
    assert_equal("'Sheet1'!$A$1:$D$20", dns[0][:value])
    assert_equal(0, dns[0][:local_sheet_id])
  end

  test "set_print_titles creates _xlnm.Print_Titles defined name" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_print_titles(rows: "1:3", cols: "A:B")

    dns = writer.defined_names
    assert_equal(1, dns.size)
    assert_equal("_xlnm.Print_Titles", dns[0][:name])
    assert_equal("'Sheet1'!$A:$B,'Sheet1'!$1:$3", dns[0][:value])
  end

  test "hash_password returns deterministic result with fixed salt" do
    salt = "\x00" * 16
    result = Xlsxrb::Ooxml::Utils.hash_password("secret", salt: salt, spin_count: 1000)

    assert_equal("SHA-512", result[:algorithm_name])
    assert_equal(1000, result[:spin_count])
    assert_equal([salt].pack("m0"), result[:salt_value])
    assert_match(%r{\A[A-Za-z0-9+/]+=*\z}, result[:hash_value])

    # Same inputs should produce same output
    result2 = Xlsxrb::Ooxml::Utils.hash_password("secret", salt: salt, spin_count: 1000)
    assert_equal(result[:hash_value], result2[:hash_value])
  end

  test "hash_password integrates with set_sheet_protection" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "protected")
    hp = Xlsxrb::Ooxml::Utils.hash_password("mypassword", spin_count: 1000)
    writer.set_sheet_protection(**hp)

    xlsx_tempfile = Tempfile.new(["xlsxrb-hash-pw", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/algorithmName="SHA-512"/, sheet_xml)
    assert_match(%r{hashValue="[A-Za-z0-9+/]+=*"}, sheet_xml)
    assert_match(%r{saltValue="[A-Za-z0-9+/]+=*"}, sheet_xml)
    assert_match(/spinCount="1000"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "hash_password supports SHA-256 algorithm" do
    result = Xlsxrb::Ooxml::Utils.hash_password("test", algorithm: "SHA-256", spin_count: 100)
    assert_equal("SHA-256", result[:algorithm_name])
    assert_equal(100, result[:spin_count])
    # SHA-256 produces 32-byte hash → 44-char base64
    assert_equal(44, result[:hash_value].length)
  end

  test "set_header_footer emits firstHeader and firstFooter elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_header_footer(:first_header, "&CFirst Page Header")
    writer.set_header_footer(:first_footer, "&CFirst Page Footer")
    writer.set_header_footer(:different_first, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-hf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/differentFirst="1"/, sheet_xml)
    assert_match(%r{<firstHeader>&amp;CFirst Page Header</firstHeader>}, sheet_xml)
    assert_match(%r{<firstFooter>&amp;CFirst Page Footer</firstFooter>}, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "set_header_footer emits differentOddEven attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_header_footer(:odd_header, "&LOdd Header")
    writer.set_header_footer(:even_header, "&LEven Header")
    writer.set_header_footer(:different_odd_even, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-hf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/differentOddEven="1"/, sheet_xml)
    assert_match(%r{<evenHeader>&amp;LEven Header</evenHeader>}, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "page_setup emits additional attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_page_setup(:page_order, "overThenDown")
    writer.set_page_setup(:black_and_white, true)
    writer.set_page_setup(:draft, true)
    writer.set_page_setup(:cell_comments, "atEnd")
    writer.set_page_setup(:first_page_number, 5)
    writer.set_page_setup(:use_first_page_number, true)
    writer.set_page_setup(:horizontal_dpi, 300)
    writer.set_page_setup(:vertical_dpi, 300)

    xlsx_tempfile = Tempfile.new(["xlsxrb-ps", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/pageOrder="overThenDown"/, sheet_xml)
    assert_match(/blackAndWhite="1"/, sheet_xml)
    assert_match(/draft="1"/, sheet_xml)
    assert_match(/cellComments="atEnd"/, sheet_xml)
    assert_match(/firstPageNumber="5"/, sheet_xml)
    assert_match(/useFirstPageNumber="1"/, sheet_xml)
    assert_match(/horizontalDpi="300"/, sheet_xml)
    assert_match(/verticalDpi="300"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "data validation emits showDropDown and imeMode attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_data_validation("A1:A10", type: "list",
                                         formula1: '"Yes,No"',
                                         hide_drop_down: true,
                                         ime_mode: "hiragana")

    xlsx_tempfile = Tempfile.new(["xlsxrb-dv", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/showDropDown="1"/, sheet_xml)
    assert_match(/imeMode="hiragana"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "alignment emits readingOrder and justifyLastLine attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(alignment: { horizontal: "distributed", reading_order: 2, justify_last_line: true })
    writer.set_cell("A1", "RTL text")
    writer.set_cell_style("A1", sid)

    xlsx_tempfile = Tempfile.new(["xlsxrb-align", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/readingOrder="2"/, styles_xml)
    assert_match(/justifyLastLine="1"/, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "alignment emits relativeIndent attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(alignment: { indent: 2, relative_indent: -1 })
    writer.set_cell("A1", "indented")
    writer.set_cell_style("A1", sid)

    xlsx_tempfile = Tempfile.new(["xlsxrb-align-ri", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/relativeIndent="-1"/, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "font emits charset attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(name: "MS Gothic", size: 11, family: 3, charset: 128)
    sid = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "test")
    writer.set_cell_style("A1", sid)

    xlsx_tempfile = Tempfile.new(["xlsxrb-charset", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/charset val="128"/, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "font emits shadow, outline, condense, extend" do
    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(name: "Arial", size: 12, bold: true, shadow: true, outline: true, condense: true, extend: true)
    sid = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "styled")
    writer.set_cell_style("A1", sid)

    xlsx_tempfile = Tempfile.new(["xlsxrb-font-effects", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<shadow/>}, styles_xml)
    assert_match(%r{<outline/>}, styles_xml)
    assert_match(%r{<condense/>}, styles_xml)
    assert_match(%r{<extend/>}, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sheetFormatPr emits outlineLevelRow, outlineLevelCol, zeroHeight, customHeight" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_format(:default_row_height, 15)
    writer.set_sheet_format(:outline_level_row, 3)
    writer.set_sheet_format(:outline_level_col, 2)
    writer.set_sheet_format(:zero_height, true)
    writer.set_sheet_format(:custom_height, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-sfp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    sheet_xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/outlineLevelRow="3"/, sheet_xml)
    assert_match(/outlineLevelCol="2"/, sheet_xml)
    assert_match(/zeroHeight="1"/, sheet_xml)
    assert_match(/customHeight="1"/, sheet_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "cellXf emits quotePrefix attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(quote_prefix: true)
    writer.set_cell("A1", "001234")
    writer.set_cell_style("A1", sid)

    xlsx_tempfile = Tempfile.new(["xlsxrb-qp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    styles_xml = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/quotePrefix="1"/, styles_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "showFormulas on sheet view" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_view(:show_formulas, true)

    sv = writer.sheet_view
    assert_equal(true, sv[:show_formulas])

    xlsx_tempfile = Tempfile.new(["test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/showFormulas="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sheetView showZeros, view, showOutlineSymbols, showRuler" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_view(:show_zeros, false)
    writer.set_sheet_view(:view, "pageBreakPreview")
    writer.set_sheet_view(:show_outline_symbols, false)
    writer.set_sheet_view(:show_ruler, false)

    xlsx_tempfile = Tempfile.new(["test-sv", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/showZeros="0"/, xml)
    assert_match(/view="pageBreakPreview"/, xml)
    assert_match(/showOutlineSymbols="0"/, xml)
    assert_match(/showRuler="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sheetView remaining attributes: topLeftCell, colorId, zoomScaleNormal, etc." do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_view(:window_protection, true)
    writer.set_sheet_view(:default_grid_color, false)
    writer.set_sheet_view(:show_white_space, false)
    writer.set_sheet_view(:top_left_cell, "B5")
    writer.set_sheet_view(:color_id, 10)
    writer.set_sheet_view(:zoom_scale_normal, 80)
    writer.set_sheet_view(:zoom_scale_sheet_layout_view, 75)
    writer.set_sheet_view(:zoom_scale_page_layout_view, 90)

    xlsx_tempfile = Tempfile.new(["test-sv2", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/windowProtection="1"/, xml)
    assert_match(/defaultGridColor="0"/, xml)
    assert_match(/showWhiteSpace="0"/, xml)
    assert_match(/topLeftCell="B5"/, xml)
    assert_match(/colorId="10"/, xml)
    assert_match(/zoomScaleNormal="80"/, xml)
    assert_match(/zoomScaleSheetLayoutView="75"/, xml)
    assert_match(/zoomScalePageLayoutView="90"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "codeName on sheet properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_property(:code_name, "MySheet")

    props = writer.sheet_properties
    assert_equal("MySheet", props[:code_name])

    xlsx_tempfile = Tempfile.new(["test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/codeName="MySheet"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sheet properties extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:filter_mode, true)
    writer.set_sheet_property(:published, false)
    writer.set_sheet_property(:enable_format_conditions_calculation, false)
    writer.set_sheet_property(:fit_to_page, true)
    writer.set_sheet_property(:auto_page_breaks, false)

    xlsx_tempfile = Tempfile.new(["test-sp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/filterMode="1"/, xml)
    assert_match(/published="0"/, xml)
    assert_match(/enableFormatConditionsCalculation="0"/, xml)
    assert_match(/fitToPage="1"/, xml)
    assert_match(/autoPageBreaks="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "workbook view visibility" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_workbook_view(:visibility, "hidden")

    views = writer.workbook_views
    assert_equal("hidden", views[:visibility])

    xlsx_tempfile = Tempfile.new(["test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/visibility="hidden"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "phonetic properties on sheet" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_phonetic_properties({ font_id: 1, type: "Hiragana", alignment: "center" })

    pp = writer.phonetic_properties
    assert_equal(1, pp[:font_id])
    assert_equal("Hiragana", pp[:type])
    assert_equal("center", pp[:alignment])

    xlsx_tempfile = Tempfile.new(["test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/phoneticPr/, xml)
    assert_match(/fontId="1"/, xml)
    assert_match(/type="Hiragana"/, xml)
    assert_match(/alignment="center"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "custom properties are written to docProps/custom.xml" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.custom_property("Project", "Alpha")
    writer.custom_property("Version", 42, type: :integer)
    writer.custom_property("Active", true, type: :boolean)

    xlsx_tempfile = Tempfile.new(["xlsxrb-custom", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer.write(xlsx_path)
    custom_xml = read_xml_from_xlsx(xlsx_path, "docProps/custom.xml")
    assert_match(/name="Project"/, custom_xml)
    assert_match(%r{<vt:lpwstr>Alpha</vt:lpwstr>}, custom_xml)
    assert_match(%r{<vt:i4>42</vt:i4>}, custom_xml)
    assert_match(%r{<vt:bool>true</vt:bool>}, custom_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_border with outline false emits outline attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      left: { style: "thin" },
      outline: false
    )
    assert_equal(1, brd_id)

    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "no-outline")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-outline", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<border[^>]*outline="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "border emits start, end, vertical, horizontal in XSD sequence order across writers" do
    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      start: { style: "thin", color: "FF112233" },
      end: { style: "medium", color: "FF445566" },
      left: { style: "thin" },
      vertical: { style: "dotted" },
      horizontal: { style: "dashed" },
      outline: false
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "logical-borders")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-border-ext", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(
      %r{<border[^>]*outline="0"[^>]*>\s*<start style="thin"><color rgb="FF112233"/></start>\s*<end style="medium"><color rgb="FF445566"/></end>\s*<left style="thin">.*<diagonal/>\s*<vertical style="dotted">.*<horizontal style="dashed">}m,
      xml_content
    )

    wb_border = Xlsxrb::Elements::Border.new(
      start: { style: :thin, color: "FF112233" },
      end: { style: :medium, color: "FF445566" },
      vertical: { style: :dotted },
      horizontal: { style: :dashed },
      outline: false
    )
    wb_styles = {
      fonts: [{ name: "Calibri", size: 11 }],
      fills: [{ pattern_type: "none" }, { pattern_type: "gray125" }],
      borders: [{}, wb_border],
      cell_formats: [{ number_format_id: 0, font_id: 0, fill_id: 0, border_id: 1 }]
    }
    wb_bytes = Xlsxrb.write(
      Xlsxrb::Elements::Workbook.new(
        sheets: [
          Xlsxrb::Elements::Worksheet.new(
            name: "Sheet1",
            rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "B", style_index: 0)])]
          )
        ],
        styles: wb_styles
      )
    )
    wb_styles_xml = read_xml_from_xlsx(StringIO.new(wb_bytes), "xl/styles.xml")
    assert_match(
      %r{<border[^>]*outline="0"[^>]*>\s*<start style="thin"><color rgb="FF112233"/></start>\s*<end style="medium"><color rgb="FF445566"/></end>\s*<left/>.*<diagonal/>\s*<vertical style="dotted"/>\s*<horizontal style="dashed"/>}m,
      wb_styles_xml
    )
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "font with auto color emits auto attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    font_id = writer.add_font(auto: true, size: 11, name: "Calibri")
    style_id = writer.add_cell_style(font_id: font_id)
    writer.set_cell("A1", "auto-color")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-auto", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(%r{<color auto="1"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "headerFooter emits scaleWithDoc and alignWithMargins" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_header_footer(:odd_header, "&CHello")
    writer.set_header_footer(:scale_with_document, false)
    writer.set_header_footer(:align_with_margins, false)
    writer.set_cell("A1", "hf")

    xlsx_tempfile = Tempfile.new(["xlsxrb-hf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/scaleWithDoc="0"/, xml_content)
    assert_match(/alignWithMargins="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "pageSetup emits copies, paperHeight, paperWidth, errors" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_page_setup(:copies, 3)
    writer.set_page_setup(:paper_height, "297mm")
    writer.set_page_setup(:paper_width, "210mm")
    writer.set_page_setup(:cell_errors, "blank")
    writer.set_page_setup(:use_printer_defaults, false)
    writer.set_cell("A1", "ps")

    xlsx_tempfile = Tempfile.new(["xlsxrb-ps", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/copies="3"/, xml_content)
    assert_match(/paperHeight="297mm"/, xml_content)
    assert_match(/paperWidth="210mm"/, xml_content)
    assert_match(/errors="blank"/, xml_content)
    assert_match(/usePrinterDefaults="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "printOptions emits gridLinesSet" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_print_option(:grid_lines_set, false)
    writer.set_cell("A1", "po")

    xlsx_tempfile = Tempfile.new(["xlsxrb-po", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/gridLinesSet="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "conditional format rule emits stdDev attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.add_conditional_format("A1:A10",
                                  type: :above_average,
                                  standard_deviation: 2,
                                  differential_format_id: writer.add_dxf(font: { bold: true }))

    xlsx_tempfile = Tempfile.new(["xlsxrb-cf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/stdDev="2"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "cfvo emits gte attribute when false" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_conditional_format("A1:A10",
                                  type: :color_scale,
                                  color_scale: {
                                    thresholds: [{ type: :min }, { type: :number, value: "50", greater_than_or_equal: false }, { type: :max }],
                                    colors: [{ rgb: "FFFF0000" }, { rgb: "FFFFFF00" }, { rgb: "FF00FF00" }]
                                  })

    xlsx_tempfile = Tempfile.new(["xlsxrb-cfvo", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/gte="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "column with phonetic attribute emits phonetic" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_column_attribute("A", :phonetic, true)
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-phonetic", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/phonetic="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "named cell style emits iLevel, hidden, customBuiltin" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_named_cell_style(
      name: "Heading 1",
      builtin_id: 16,
      outline_level: 0,
      hidden: true,
      custom_builtin: true
    )
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-cs", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/iLevel="0"/, xml_content)
    assert_match(/hidden="1"/, xml_content)
    assert_match(/customBuiltin="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "xf entry emits pivotButton attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(pivot_button: true)
    writer.set_cell("A1", "pivot")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-pivot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/pivotButton="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "sheetFormatPr emits thickTop and thickBottom" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_format(:default_row_height, 15)
    writer.set_sheet_format(:thick_top, true)
    writer.set_sheet_format(:thick_bottom, true)
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-sfp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/thickTop="1"/, xml_content)
    assert_match(/thickBottom="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "dataValidations container emits disablePrompts, xWindow, yWindow" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_data_validations_option(:disable_prompts, true)
    writer.set_data_validations_option(:x_window, 100)
    writer.set_data_validations_option(:y_window, 200)
    writer.add_data_validation("A1:A10", type: "whole", formula1: "1", formula2: "100")
    writer.set_cell("A1", 50)

    xlsx_tempfile = Tempfile.new(["xlsxrb-dvo", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/disablePrompts="1"/, xml_content)
    assert_match(/xWindow="100"/, xml_content)
    assert_match(/yWindow="200"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "border with vertical and horizontal sides" do
    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      vertical: { style: "thin", color: "FF00FF00" },
      horizontal: { style: "dashed", color: "FF0000FF" }
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "vh")
    writer.set_cell_style("A1", style_id)

    xlsx_tempfile = Tempfile.new(["xlsxrb-bvh", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<vertical style="thin">/, xml_content)
    assert_match(/<horizontal style="dashed">/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "row break with extended attributes emits min, max, pt" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_row_break({ id: 10, min: 2, max: 8, manual: true, pivot_table: true })
    writer.set_cell("A1", "brk")

    xlsx_tempfile = Tempfile.new(["xlsxrb-brk", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/min="2"/, xml_content)
    assert_match(/max="8"/, xml_content)
    assert_match(/man="1"/, xml_content)
    assert_match(/pt="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "row with phonetic attribute emits ph" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_row_phonetic(1)
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-ph", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<row[^>]*ph="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "definedName emits extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_defined_name("MyName", "Sheet1!$A$1",
                            comment: "A comment", description: "A desc",
                            function: true, vb_procedure: true, xlm: true,
                            shortcut_key: "A", publish_to_server: true, workbook_parameter: true)
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-dn", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/comment="A comment"/, xml_content)
    assert_match(/description="A desc"/, xml_content)
    assert_match(/function="1"/, xml_content)
    assert_match(/vbProcedure="1"/, xml_content)
    assert_match(/xlm="1"/, xml_content)
    assert_match(/shortcutKey="A"/, xml_content)
    assert_match(/publishToServer="1"/, xml_content)
    assert_match(/workbookParameter="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "fileVersion element emits appName and lastEdited" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_file_version(:app_name, "xl")
    writer.set_file_version(:last_edited, "7")
    writer.set_file_version(:lowest_edited, "7")
    writer.set_file_version(:rup_build, "27425")
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-fv", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/appName="xl"/, xml_content)
    assert_match(/lastEdited="7"/, xml_content)
    assert_match(/lowestEdited="7"/, xml_content)
    assert_match(/rupBuild="27425"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "fileSharing element emits readOnlyRecommended and userName" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_file_sharing(:read_only_recommended, true)
    writer.set_file_sharing(:user_name, "TestUser")
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-fs", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/readOnlyRecommended="1"/, xml_content)
    assert_match(/userName="TestUser"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits protectedRanges in worksheet XML" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.add_protected_range(name: "EditArea", sqref: "A1:B10")
    writer.add_protected_range(name: "SecureRange", sqref: "C1:D5", algorithm_name: "SHA-512",
                               hash_value: "abc123", salt_value: "salt456", spin_count: 100_000)

    xlsx_tempfile = Tempfile.new(["xlsxrb-pr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<protectedRanges>/, xml_content)
    assert_match(/sqref="A1:B10"/, xml_content)
    assert_match(/name="EditArea"/, xml_content)
    assert_match(/algorithmName="SHA-512"/, xml_content)
    assert_match(/hashValue="abc123"/, xml_content)
    assert_match(/saltValue="salt456"/, xml_content)
    assert_match(/spinCount="100000"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits indexedColors and mruColors in stylesheet" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_indexed_colors(%w[FF000000 FFFFFFFF FFFF0000])
    writer.set_mru_colors([{ rgb: "FF00FF00" }, { theme: 3, tint: 0.4 }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-colors", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<colors>/, xml_content)
    assert_match(/<indexedColors>/, xml_content)
    assert_match(%r{<rgbColor rgb="FF000000"/>}, xml_content)
    assert_match(%r{<rgbColor rgb="FFFFFFFF"/>}, xml_content)
    assert_match(%r{<rgbColor rgb="FFFF0000"/>}, xml_content)
    assert_match(/<mruColors>/, xml_content)
    assert_match(/rgb="FF00FF00"/, xml_content)
    assert_match(/theme="3"/, xml_content)
    assert_match(/tint="0.4"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits tableStyles in stylesheet" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    dxf_id = writer.add_dxf(font: { bold: true })
    writer.set_table_styles_option(:default_table_style, "TableStyleMedium2")
    writer.set_table_styles_option(:default_pivot_style, "PivotStyleLight16")
    writer.add_table_style(name: "MyStyle", elements: [
                             { type: "wholeTable", differential_format_id: dxf_id },
                             { type: :header_row, differential_format_id: dxf_id, size: 2 }
                           ], pivot: false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-ts", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/styles.xml")
    assert_match(/<tableStyles /, xml_content)
    assert_match(/defaultTableStyle="TableStyleMedium2"/, xml_content)
    assert_match(/defaultPivotStyle="PivotStyleLight16"/, xml_content)
    assert_match(/name="MyStyle"/, xml_content)
    assert_match(/pivot="0"/, xml_content)
    assert_match(/type="wholeTable"/, xml_content)
    assert_match(/type="headerRow"/, xml_content)
    assert_match(/size="2"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits cellWatches in worksheet XML" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.set_cell("B2", 200)
    writer.add_cell_watch("A1")
    writer.add_cell_watch("B2")

    xlsx_tempfile = Tempfile.new(["xlsxrb-cw", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<cellWatches>/, xml_content)
    assert_match(%r{<cellWatch r="A1"/>}, xml_content)
    assert_match(%r{<cellWatch r="B2"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dataConsolidate in worksheet XML" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_data_consolidate(
      function: "average", start_labels: true, left_labels: true, link: true,
      data_refs: [{ ref: "A1:B10", sheet: "Sheet1" }, { ref: "C1:D10", name: "Range2" }]
    )

    xlsx_tempfile = Tempfile.new(["xlsxrb-dc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<dataConsolidate /, xml_content)
    assert_match(/function="average"/, xml_content)
    assert_match(/startLabels="1"/, xml_content)
    assert_match(/leftLabels="1"/, xml_content)
    assert_match(/link="1"/, xml_content)
    assert_match(/<dataRefs count="2">/, xml_content)
    assert_match(/ref="A1:B10"/, xml_content)
    assert_match(/sheet="Sheet1"/, xml_content)
    assert_match(/name="Range2"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits sheetPr sync and transition attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:sync_horizontal, true)
    writer.set_sheet_property(:sync_vertical, true)
    writer.set_sheet_property(:sync_ref, "A1")
    writer.set_sheet_property(:transition_evaluation, true)
    writer.set_sheet_property(:transition_entry, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-sp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/syncHorizontal="1"/, xml_content)
    assert_match(/syncVertical="1"/, xml_content)
    assert_match(/syncRef="A1"/, xml_content)
    assert_match(/transitionEvaluation="1"/, xml_content)
    assert_match(/transitionEntry="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits workbookPr extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_workbook_property(:show_border_unselected_tables, false)
    writer.set_workbook_property(:prompted_solutions, true)
    writer.set_workbook_property(:show_ink_annotation, false)
    writer.set_workbook_property(:save_external_link_values, false)
    writer.set_workbook_property(:show_pivot_chart_filter, true)
    writer.set_workbook_property(:allow_refresh_query, true)
    writer.set_workbook_property(:publish_items, true)
    writer.set_workbook_property(:date_compatibility, false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-wbpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/showBorderUnselectedTables="0"/, xml_content)
    assert_match(/promptedSolutions="1"/, xml_content)
    assert_match(/showInkAnnotation="0"/, xml_content)
    assert_match(/saveExternalLinkValues="0"/, xml_content)
    assert_match(/showPivotChartFilter="1"/, xml_content)
    assert_match(/allowRefreshQuery="1"/, xml_content)
    assert_match(/publishItems="1"/, xml_content)
    assert_match(/dateCompatibility="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits scenarios in worksheet XML" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.set_scenarios(
      current: 0, show: 0,
      scenarios: [
        {
          name: "Best Case", user: "Admin", comment: "Optimistic",
          input_cells: [{ r: "A1", val: "200" }, { r: "B1", val: "300" }]
        }
      ]
    )

    xlsx_tempfile = Tempfile.new(["xlsxrb-sc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<scenarios /, xml_content)
    assert_match(/current="0"/, xml_content)
    assert_match(/name="Best Case"/, xml_content)
    assert_match(/user="Admin"/, xml_content)
    assert_match(/r="A1"/, xml_content)
    assert_match(/val="200"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits outlinePr applyStyles attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:apply_styles, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-ol", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/applyStyles="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits outlinePr showOutlineSymbols attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:show_outline_symbols, false)

    xlsx_tempfile = Tempfile.new(["xlsxrb-sos", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/showOutlineSymbols="0"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits tabColor with indexed attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:tab_color_indexed, 10)

    xlsx_tempfile = Tempfile.new(["xlsxrb-tci", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<tabColor indexed="10"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits tabColor with auto attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:tab_color_auto, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-tca", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<tabColor auto="1"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits fileRecoveryPr element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_file_recovery_property(:auto_recover, false)
    writer.set_file_recovery_property(:crash_save, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-frp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/autoRecover="0"/, xml_content)
    assert_match(/crashSave="1"/, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits sheetCalcPr fullCalcOnLoad" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    writer.set_sheet_property(:full_calculation_on_load, true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-scp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    xml_content = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(%r{<sheetCalcPr fullCalcOnLoad="1"/>}, xml_content)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits table extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.add_table("A1:B5", columns: %w[Name Age],
                              header_row_count: 0, published: true, comment: "Test table",
                              insert_row: true, insert_row_shift: true,
                              header_row_differential_format_id: 1, data_differential_format_id: 2, totals_row_differential_format_id: 3)
    xlsx_path = File.join(Dir.tmpdir, "table_ext_attrs_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    tbl_xml = read_xml_from_xlsx(xlsx_path, "xl/tables/table1.xml")
    assert_match(/headerRowCount="0"/, tbl_xml)
    assert_match(/published="1"/, tbl_xml)
    assert_match(/comment="Test table"/, tbl_xml)
    assert_match(/insertRow="1"/, tbl_xml)
    assert_match(/insertRowShift="1"/, tbl_xml)
    assert_match(/headerRowDxfId="1"/, tbl_xml)
    assert_match(/dataDxfId="2"/, tbl_xml)
    assert_match(/totalsRowDxfId="3"/, tbl_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_table with border dxfId, cellStyle, tableType, connectionId" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.add_table("A1:B5", columns: %w[Name Age],
                              header_row_border_differential_format_id: 10,
                              table_border_differential_format_id: 11,
                              totals_row_border_differential_format_id: 12,
                              header_row_cell_style: "HeaderStyle",
                              totals_row_cell_style: "TotalsStyle",
                              connection_id: 5,
                              table_type: "queryTable")
    tbls = writer.tables
    assert_equal(10, tbls[0][:header_row_border_differential_format_id])
    assert_equal(11, tbls[0][:table_border_differential_format_id])
    assert_equal(12, tbls[0][:totals_row_border_differential_format_id])
    assert_equal("HeaderStyle", tbls[0][:header_row_cell_style])
    assert_equal("TotalsStyle", tbls[0][:totals_row_cell_style])
    assert_equal(5, tbls[0][:connection_id])
    assert_equal("queryTable", tbls[0][:table_type])
  end

  test "emits ignoredErrors element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "123")
    writer.add_ignored_error(sqref: "A1:B2", number_stored_as_text: true, evaluation_error: true)
    xlsx_path = File.join(Dir.tmpdir, "ignored_errors_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<ignoredErrors>/, xml)
    assert_match(%r{<ignoredError sqref="A1:B2" evalError="1" numberStoredAsText="1"/>}, xml)
    assert_match(%r{</ignoredErrors>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits definedName extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_defined_name("MyFunc", "Sheet1!$A$1",
                            function_group_id: 4, custom_menu: "My Menu",
                            help: "Help text", status_bar: "Status text")
    xlsx_path = File.join(Dir.tmpdir, "dn_ext_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/functionGroupId="4"/, xml)
    assert_match(/customMenu="My Menu"/, xml)
    assert_match(/help="Help text"/, xml)
    assert_match(/statusBar="Status text"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits conditionalFormatting pivot attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_conditional_format("A1:A10", type: :cell_is, operator: :greater_than,
                                            formulas: "5", differential_format_id: 0, priority: 1, pivot: true)
    xlsx_path = File.join(Dir.tmpdir, "cf_pivot_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/<conditionalFormatting sqref="A1:A10" pivot="1">/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits comment guid and shapeId attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_comment("A1", "Note", guid: "{12345678-1234-1234-1234-123456789ABC}", shape_id: 1025)
    xlsx_path = File.join(Dir.tmpdir, "comment_guid_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/comments1.xml")
    assert_match(/guid="\{12345678-1234-1234-1234-123456789ABC\}"/, xml)
    assert_match(/shapeId="1025"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits autoFilter extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Date")
    writer.set_auto_filter("A1:B10")
    writer.add_filter_column(0, { type: :filters, values: %w[Alice],
                                  calendar_type: "gregorian",
                                  date_group_items: [{ date_time_grouping: "year", year: 2024 }],
                                  hidden_button: true, show_button: false })
    writer.add_filter_column(1, { type: :top10, top: true, value: 5, filter_value: 4.5 })
    xlsx_path = File.join(Dir.tmpdir, "af_ext_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/hiddenButton="1"/, xml)
    assert_match(/showButton="0"/, xml)
    assert_match(/calendarType="gregorian"/, xml)
    assert_match(/dateGroupItem dateTimeGrouping="year" year="2024"/, xml)
    assert_match(/filterVal="4.5"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes top=\"0\" for a top10 filter that takes the bottom values" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_auto_filter("A1:B10")
    writer.add_filter_column(0, { type: :top10, top: false, value: 5 })
    writer.add_filter_column(1, { type: :top10, value: 5 })
    xlsx_path = File.join(Dir.tmpdir, "af_top10_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    # top defaults to true in the schema, so leaving it out would make it a top filter.
    assert_equal(['<top10 top="0" val="5"/>', '<top10 val="5"/>'], xml.scan(/<top10[^>]*>/))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits selection pane and activeCellId attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_selection("B2", sqref: "B2:C3", pane: "bottomRight", active_cell_id: 1)
    xlsx_path = File.join(Dir.tmpdir, "sel_pane_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/pane="bottomRight"/, xml)
    assert_match(/activeCellId="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits sortState extended attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Value")
    writer.set_auto_filter("A1:B10")
    writer.set_sort_state("A2:B10",
                          [{ ref: "A2:A10", sort_by: "cellColor", differential_format_id: 0 }],
                          column_sort: true, case_sensitive: true, sort_method: "pinYin")
    xlsx_path = File.join(Dir.tmpdir, "sort_ext_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/columnSort="1"/, xml)
    assert_match(/caseSensitive="1"/, xml)
    assert_match(/sortMethod="pinYin"/, xml)
    assert_match(/sortBy="cellColor"/, xml)
    assert_match(/dxfId="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits iconSet percent attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_conditional_format("A1:A5", type: :icon_set, priority: 1,
                                           icon_set: { icon_style: :three_arrows, percent: false,
                                                       thresholds: [{ type: :min }, { type: :number, value: "33" }, { type: :number, value: "67" }] })
    xlsx_path = File.join(Dir.tmpdir, "icon_pct_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/worksheets/sheet1.xml")
    assert_match(/percent="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits workbook conformance attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_property(:conformance, "transitional")
    xlsx_path = File.join(Dir.tmpdir, "conformance_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/workbook.xml")
    assert_match(/conformance="transitional"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotCacheDefinition optional attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0], data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           cache: { save_data: false, enable_refresh: false, refreshed_by: "Bot", refreshed_version: 6,
                                    created_version: 5, record_count: 99, optimize_memory: true })
    xlsx_path = File.join(Dir.tmpdir, "pcd_attrs_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotCache/pivotCacheDefinition1.xml")
    assert_match(/saveData="0"/, xml)
    assert_match(/enableRefresh="0"/, xml)
    assert_match(/refreshedBy="Bot"/, xml)
    assert_match(/refreshedVersion="6"/, xml)
    assert_match(/createdVersion="5"/, xml)
    assert_match(/recordCount="99"/, xml)
    assert_match(/optimizeMemory="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits location rowPageCount and colPageCount on pivot table" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0], data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           row_page_count: 2, column_page_count: 3)
    xlsx_path = File.join(Dir.tmpdir, "loc_page_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/rowPageCount="2"/, xml)
    assert_match(/colPageCount="3"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotField per-field attributes via field_attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           field_attrs: {
                             0 => { compact: false, outline: false, subtotal_top: false,
                                    show_all: true, number_format_id: 164, sort_type: "ascending" }
                           })
    xlsx_path = File.join(Dir.tmpdir, "field_attrs_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/compact="0"/, xml)
    assert_match(/outline="0"/, xml)
    assert_match(/subtotalTop="0"/, xml)
    assert_match(/showAll="1"/, xml)
    assert_match(/numFmtId="164"/, xml)
    assert_match(/sortType="ascending"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits cacheField caption and formula via field_attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           field_attrs: {
                             0 => { cache_caption: "Category", cache_formula: "='Sheet1'!A1", cache_number_format_id: 49 }
                           })
    xlsx_path = File.join(Dir.tmpdir, "cache_field_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotCache/pivotCacheDefinition1.xml")
    assert_match(/caption="Category"/, xml)
    assert_match(/formula="=&apos;Sheet1&apos;!A1"/, xml)
    assert_match(/numFmtId="49"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotField defaultSubtotal, insertBlankRow, insertPageBreak, includeNewItemsInFilter via field_attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           field_attrs: {
                             0 => { default_subtotal: false, insert_blank_row: true,
                                    insert_page_break: true, include_new_items_in_filter: true }
                           })
    xlsx_path = File.join(Dir.tmpdir, "pf_ext_attrs_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/defaultSubtotal="0"/, xml)
    assert_match(/insertBlankRow="1"/, xml)
    assert_match(/insertPageBreak="1"/, xml)
    assert_match(/includeNewItemsInFilter="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotTableDefinition extended display and layout attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           multiple_field_filters: false, show_drill: false,
                           show_data_tips: false, enable_drill: false,
                           show_member_property_tips: false,
                           item_print_titles: true, field_print_titles: true,
                           preserve_formatting: false,
                           page_over_then_down: true, page_wrap: 3)
    xlsx_path = File.join(Dir.tmpdir, "ptd_ext_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/multipleFieldFilters="0"/, xml)
    assert_match(/showDrill="0"/, xml)
    assert_match(/showDataTips="0"/, xml)
    assert_match(/enableDrill="0"/, xml)
    assert_match(/showMemberPropertyTips="0"/, xml)
    assert_match(/itemPrintTitles="1"/, xml)
    assert_match(/fieldPrintTitles="1"/, xml)
    assert_match(/preserveFormatting="0"/, xml)
    assert_match(/pageOverThenDown="1"/, xml)
    assert_match(/pageWrap="3"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotTableDefinition compactData and outlineData attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           compact_data: false, outline_data: true)
    xlsx_path = File.join(Dir.tmpdir, "ptd_cd_od_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/compactData="0"/, xml)
    assert_match(/outlineData="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotTableDefinition showMultipleLabel and showDataDropDown attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           show_multiple_label: false, show_data_drop_down: false)
    xlsx_path = File.join(Dir.tmpdir, "ptd_sml_sddd_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/showMultipleLabel="0"/, xml)
    assert_match(/showDataDropDown="0"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotTableDefinition editData and disableFieldList attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           edit_data: true, disable_field_list: true)
    xlsx_path = File.join(Dir.tmpdir, "ptd_ed_dfl_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/editData="1"/, xml)
    assert_match(/disableFieldList="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits pivotTableDefinition visualTotals and printDrill attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           visual_totals: false, print_drill: true)
    xlsx_path = File.join(Dir.tmpdir, "ptd_vt_pd_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/pivotTables/pivotTable1.xml")
    assert_match(/visualTotals="0"/, xml)
    assert_match(/printDrill="1"/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart plotVisOnly and dispBlanksAs attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     plot_visible_only: true, display_blanks_as: "zero")
    xlsx_path = File.join(Dir.tmpdir, "chart_pvo_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:plotVisOnly val="1"/>}, xml)
    assert_match(%r{<c:dispBlanksAs val="zero"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart varyColors attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1" }],
                     vary_colors: true)
    xlsx_path = File.join(Dir.tmpdir, "chart_vc_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:varyColors val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart style element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     style: 26)
    xlsx_path = File.join(Dir.tmpdir, "chart_style_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:style val="26"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits autoTitleDeleted element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     auto_title_deleted: true)
    xlsx_path = File.join(Dir.tmpdir, "auto_title_deleted_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:autoTitleDeleted val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits roundedCorners element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     rounded_corners: true)
    xlsx_path = File.join(Dir.tmpdir, "rounded_corners_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:roundedCorners val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart protection element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     protection: { chart_object: true, data: true, formatting: false,
                                   selection: true, user_interface: true })
    xlsx_path = File.join(Dir.tmpdir, "chart_protection_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:protection>/, xml)
    assert_match(%r{<c:chartObject val="1"/>}, xml)
    assert_match(%r{<c:data val="1"/>}, xml)
    assert_match(%r{<c:formatting val="0"/>}, xml)
    assert_match(%r{<c:selection val="1"/>}, xml)
    assert_match(%r{<c:userInterface val="1"/>}, xml)
    assert_match(%r{</c:protection>.*<c:chart>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits showBubbleSize in data labels" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_bubble_size: true })
    xlsx_path = File.join(Dir.tmpdir, "show_bubble_size_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:showBubbleSize val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits separator in data labels" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, separator: ", " })
    xlsx_path = File.join(Dir.tmpdir, "separator_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:separator>, </c:separator>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits showLeaderLines and leaderLines in dLbls" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, show_leader_lines: true, leader_lines: { line: { color: "FF0000", width: 0.5, dash: :dash } } })
    xlsx_path = File.join(Dir.tmpdir, "leader_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:showLeaderLines val="1"/>}, xml)
    assert_match(%r{<c:leaderLines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:leaderLines>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits plain leaderLines element without spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, show_leader_lines: true, leader_lines: true })
    xlsx_path = File.join(Dir.tmpdir, "leader_plain_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:showLeaderLines val="1"/>}, xml)
    assert_match(%r{<c:leaderLines/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLblPos in data labels" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { position: "outEnd", show_value: true })
    xlsx_path = File.join(Dir.tmpdir, "dlblpos_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLblPos val="outEnd"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits tickLblPos on chart axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { tick_label_position: "low" },
                     value_axis: { tick_label_position: "none" })
    xlsx_path = File.join(Dir.tmpdir, "tick_lbl_pos_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:tickLblPos val="low"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:tickLblPos val="none"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits majorGridlines on chart axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { major_gridlines: true })
    xlsx_path = File.join(Dir.tmpdir, "gridlines_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:majorGridlines/>.*</c:valAx>}m, xml)
    refute_match(%r{<c:catAx>.*<c:majorGridlines/>.*</c:catAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits minorGridlines on chart axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { minor_gridlines: true })
    xlsx_path = File.join(Dir.tmpdir, "minor_gridlines_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:minorGridlines/>.*</c:catAx>}m, xml)
    refute_match(%r{<c:valAx>.*<c:minorGridlines/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits gridlines with spPr formatting" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { major_gridlines: { line: { color: "CCCCCC", width: 0.5, dash: :dash } } })
    xlsx_path = File.join(Dir.tmpdir, "gridlines_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="CCCCCC"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chartSpace spPr with chart_fill and chart_line_color" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { fill: { color: "EEEEEE" }, line: { color: "333333", width: 1.0 } })
    xlsx_path = File.join(Dir.tmpdir, "chart_space_fill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{</c:chart>.*<c:spPr>.*<a:solidFill>.*<a:srgbClr val="EEEEEE"/>.*</a:solidFill>.*<a:ln w="12700">.*<a:solidFill>.*<a:srgbClr val="333333"/>.*</a:solidFill>.*</a:ln>.*</c:spPr>.*</c:chartSpace>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chartSpace spPr with chart_line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { line: { color: "333333", dash: :large_dash } })
    xlsx_path = File.join(Dir.tmpdir, "chart_space_ld_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{</c:chart>.*<c:spPr>.*<a:ln><a:solidFill><a:srgbClr val="333333"/></a:solidFill><a:prstDash val="lgDash"/></a:ln>.*</c:spPr>.*</c:chartSpace>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chartSpace spPr with chart_no_fill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { fill: { none: true } })
    xlsx_path = File.join(Dir.tmpdir, "chart_space_nf_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{</c:chart>.*<c:spPr><a:noFill/></c:spPr>.*</c:chartSpace>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits showDLblsOverMax element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     show_data_labels_over_max: true)
    xlsx_path = File.join(Dir.tmpdir, "show_dlbls_over_max_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:showDLblsOverMax val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits configurable axis delete attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { delete: true },
                     value_axis: { delete: false })
    xlsx_path = File.join(Dir.tmpdir, "axis_delete_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:delete val="1"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:delete val="0"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits configurable axis orientation" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { orientation: "maxMin" })
    xlsx_path = File.join(Dir.tmpdir, "axis_orient_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:orientation val="maxMin"/>.*</c:valAx>}m, xml)
    assert_match(%r{<c:catAx>.*<c:orientation val="minMax"/>.*</c:catAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits gapWidth and overlap for bar charts" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     gap_width: 200, overlap: -25)
    xlsx_path = File.join(Dir.tmpdir, "gap_width_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:gapWidth val="200"/>}, xml)
    assert_match(%r{<c:overlap val="-25"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legend overlay element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     legend: { position: "b", overlay: true })
    xlsx_path = File.join(Dir.tmpdir, "legend_overlay_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legend><c:legendPos val="b"/><c:overlay val="1"/></c:legend>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits view3D element with all properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     view_3d: { rotation_x: 15, rotation_y: 20, right_angle_axes: true, perspective: 15,
                                height_percent: 150, depth_percent: 200 })
    xlsx_path = File.join(Dir.tmpdir, "view3d_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:view3D>.*<c:rotX val="15"/>.*<c:hPercent val="150"/>.*<c:rotY val="20"/>.*<c:depthPercent val="200"/>.*<c:rAngAx val="1"/>.*<c:perspective val="30"/>.*</c:view3D>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits numFmt on cat and val axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { number_format: { format_code: "General", source_linked: true } },
                     value_axis: { number_format: { format_code: "0.00", source_linked: false } })
    xlsx_path = File.join(Dir.tmpdir, "axis_numfmt_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:numFmt formatCode="General" sourceLinked="1"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:numFmt formatCode="0.00" sourceLinked="0"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits majorTickMark and minorTickMark on axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { major_tick_mark: "out", minor_tick_mark: "in" },
                     value_axis: { major_tick_mark: "cross", minor_tick_mark: "none" })
    xlsx_path = File.join(Dir.tmpdir, "tick_marks_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:majorTickMark val="out"/>.*<c:minorTickMark val="in"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:majorTickMark val="cross"/>.*<c:minorTickMark val="none"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits crosses on cat and val axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { crosses: "autoZero" },
                     value_axis: { crosses: "max" })
    xlsx_path = File.join(Dir.tmpdir, "axis_crosses_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:crossAx val="2"/><c:crosses val="autoZero"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:crossAx val="1"/><c:crosses val="max"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits crossBetween, majorUnit, minorUnit on val axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { cross_between: "between", major_unit: 10, minor_unit: 2 })
    xlsx_path = File.join(Dir.tmpdir, "val_ax_ext_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:crossBetween val="between"/>.*<c:majorUnit val="10"/>.*<c:minorUnit val="2"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits scaling min and max on axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { min: 0, max: 100 })
    xlsx_path = File.join(Dir.tmpdir, "scaling_minmax_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:scaling>.*<c:max val="100"/>.*<c:min val="0"/>.*</c:scaling>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits logBase in scaling on val axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { log_base: 10 })
    xlsx_path = File.join(Dir.tmpdir, "logbase_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:scaling><c:logBase val="10"/>.*</c:scaling>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits firstSliceAng and holeSize for doughnut charts" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :doughnut,
                     series: [{ values: "Sheet1!$A$1" }],
                     first_slice_angle: 90, hole_size: 50)
    xlsx_path = File.join(Dir.tmpdir, "doughnut_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:firstSliceAng val="90"/>}, xml)
    assert_match(%r{<c:holeSize val="50"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits smooth and marker for line charts" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     smooth: true, marker: true)
    xlsx_path = File.join(Dir.tmpdir, "line_smooth_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:marker val="1"/>}, xml)
    assert_match(%r{<c:smooth val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits scatterStyle and radarStyle for respective chart types" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :scatter,
                     series: [{ values: "Sheet1!$A$1" }],
                     scatter_style: "smoothMarker")
    writer.add_chart(type: :radar,
                     series: [{ values: "Sheet1!$A$1" }],
                     radar_style: "filled")
    xlsx_path = File.join(Dir.tmpdir, "scatter_radar_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml1 = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    xml2 = read_xml_from_xlsx(xlsx_path, "xl/charts/chart2.xml")
    assert_match(%r{<c:scatterStyle val="smoothMarker"/>}, xml1)
    assert_match(%r{<c:radarStyle val="filled"/>}, xml2)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits configurable axPos on cat and val axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { position: "t" },
                     value_axis: { position: "r" })
    xlsx_path = File.join(Dir.tmpdir, "axis_pos_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:axPos val="t"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:axPos val="r"/>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits gapDepth and shape for 3D bar charts" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar3d,
                     series: [{ values: "Sheet1!$A$1" }],
                     gap_depth: 150, bar_shape: "cylinder")
    xlsx_path = File.join(Dir.tmpdir, "bar3d_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:gapDepth val="150"/>}, xml)
    assert_match(%r{<c:shape val="cylinder"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "the shared items of a pivot field say which kinds of values they have" do
    attributes = lambda do |values|
      xml = Xlsxrb::Ooxml::XmlBuilder.build(declaration: :plain) { |builder| Xlsxrb::Ooxml::Writer.new.send(:write_shared_items_xml, builder, values, []) }
      xml[/<sharedItems([^>]*)>/, 1].strip
    end
    # Excel opened a file with each of these, and refused the ones with numbers and texts without containsMixedTypes.
    { [1, "x"] => 'containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="1" maxValue="1" count="2"',
      [true, 1.5] => 'containsMixedTypes="1" containsNumber="1" minValue="1.5" maxValue="1.5" count="2"',
      ["x", nil, 1] => 'containsBlank="1" containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="1" maxValue="1" count="3"',
      [true, false] => 'count="2"', [false] => 'count="1"', %w[x y] => 'count="2"', [nil, "x"] => 'containsBlank="1" count="2"',
      [1, 2] => 'containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="2" count="2"' }.each { |values, expected| assert_equal(expected, attributes.call(values)) }
  end

  test "3D bubbles are a setting of each bubble series, and of no other one" do
    written = lambda do |**options|
      Tempfile.create(["bubble3d", ".xlsx"]) do |file|
        writer = Xlsxrb::Ooxml::Writer.new
        writer.set_cell("A1", 1)
        writer.add_chart(series: [{ values: "Sheet1!$A$1" }, { values: "Sheet1!$A$1", bubble_sizes: "Sheet1!$A$1" }], **options)
        writer.write(file.path)
        read_xml_from_xlsx(file.path, "xl/charts/chart1.xml").scan(%r{<c:bubble3D[^>]*/>(?=</c:ser>)|<c:bubble3D[^>]*>})
      end
    end
    assert_equal(['<c:bubble3D val="1"/>'] * 2, written.call(type: :bubble, bubble_3d: true))
    assert_equal(['<c:bubble3D val="0"/>'] * 2, written.call(type: :bubble, bubble_3d: false))
    assert_equal([], written.call(type: :bubble))
    assert_equal([], written.call(type: :column, bubble_3d: true))
  end

  test "emits bubble chart properties" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bubble,
                     series: [{ values: "Sheet1!$A$1" }],
                     bubble_3d: true, bubble_scale: 200,
                     show_negative_bubbles: false, size_represents: "w")
    xlsx_path = File.join(Dir.tmpdir, "bubble_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    # Excel does not open a file with bubble3D next to bubbleScale, where the schema has it too.
    assert_match(%r{<c:bubble3D val="1"/></c:ser><c:bubbleScale val="200"/>}, xml)
    assert_match(%r{<c:showNegBubbles val="0"/>}, xml)
    assert_match(%r{<c:sizeRepresents val="w"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits crossesAt on cat and val axes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { crosses_at: 3.5 },
                     value_axis: { crosses_at: 10.0 })
    xlsx_path = File.join(Dir.tmpdir, "crosses_at_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:crossesAt val="3.5"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:crossesAt val="10"/>.*</c:valAx>}m, xml)
    assert_no_match(/<c:crosses /, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits wireframe for surface chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     wireframe: true)
    xlsx_path = File.join(Dir.tmpdir, "wireframe_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:wireframe val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits surface3DChart with three axis IDs and serAx" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :surface3d,
                     series: [{ values: "Sheet1!$A$1" }],
                     wireframe: true)
    xlsx_path = File.join(Dir.tmpdir, "surface3d_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:surface3DChart>/, xml)
    assert_match(%r{<c:wireframe val="1"/>}, xml)
    # 3 axIds in the chart type element
    assert_match(%r{<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/>}, xml)
    assert_match(%r{<c:serAx><c:axId val="3"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits serAx options in 3D chart XML" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(
      type: :surface3d,
      series: [{ values: "Sheet1!$A$1" }],
      series_axis: { orientation: "maxMin", delete: true, position: "t", major_tick_mark: "cross", minor_tick_mark: "none", tick_label_position: "low", tick_label_skip: 2, tick_mark_skip: 4 }
    )
    Tempfile.create(["xlsxrb-serax-w", ".xlsx"]) do |f|
      f.close
      writer.write(f.path)
      xml = read_xml_from_xlsx(f.path, "xl/charts/chart1.xml")
      assert_match(%r{<c:serAx>.*<c:orientation val="maxMin"/>.*<c:delete val="1"/>.*<c:axPos val="t"/>.*<c:majorTickMark val="cross"/>.*<c:minorTickMark val="none"/>.*<c:tickLblPos val="low"/>.*<c:crossAx val="2"/>.*<c:tickLblSkip val="2"/>.*<c:tickMarkSkip val="4"/>.*</c:serAx>}m, xml)
    end
  end

  test "emits dTable with all boolean children" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_table: { show_horizontal_border: true, show_vertical_border: true, show_outline: true, show_keys: true })
    xlsx_path = File.join(Dir.tmpdir, "dtable_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:dTable>/, xml)
    assert_match(%r{<c:showHorzBorder val="1"/>}, xml)
    assert_match(%r{<c:showVertBorder val="1"/>}, xml)
    assert_match(%r{<c:showOutline val="1"/>}, xml)
    assert_match(%r{<c:showKeys val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series spPr solidFill when fill_color specified" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", fill: { color: "FF0000" } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_fill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits plot area spPr solidFill when plot_area_fill specified" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     plot_area: { fill: { color: "F0F0F0" } })
    xlsx_path = File.join(Dir.tmpdir, "plotfill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{</c:valAx><c:spPr><a:solidFill><a:srgbClr val="F0F0F0"/></a:solidFill></c:spPr></c:plotArea>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legendEntry with idx and delete" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     legend: { position: "r", entries: [{ index: 0, delete: true }] })
    xlsx_path = File.join(Dir.tmpdir, "legentry_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legendEntry with font txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     legend: { position: "r",
                               entries: [{ index: 0, font: { size: 12, bold: true, name: "Arial" } }] })
    xlsx_path = File.join(Dir.tmpdir, "legentry_font_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legendEntry><c:idx val="0"/><c:txPr>.*<a:defRPr sz="1200" b="1"><a:latin typeface="Arial"/></a:defRPr>}m, xml)
    assert_no_match(/<c:legendEntry>.*<c:delete/m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series spPr with line color and width" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1", line: { color: "0000FF", width: 2 } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_line_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series spPr with both fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", fill: { color: "FF0000" }, line: { color: "0000FF", width: 1 } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_fill_line_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="12700">}, xml)
    assert_match(%r{<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series marker with symbol and size" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1", marker: { symbol: "diamond", size: 8 } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_marker_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:marker><c:symbol val="diamond"/><c:size val="8"/></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series marker with fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", size: 6, fill: { color: "FF0000" }, line: { color: "000000", width: 1 } } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_mkfill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series marker line dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", line: { color: "000000", dash: :dash } } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_mkld_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series marker noFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", fill: { none: true } } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_mknf_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:noFill/></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits series marker no line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", fill: { color: "FF0000" }, line: { none: true } } }])
    xlsx_path = File.join(Dir.tmpdir, "ser_mknl_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits invertIfNegative on series" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", invert_if_negative: true }])
    xlsx_path = File.join(Dir.tmpdir, "ser_iin_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:invertIfNegative val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits explosion on series and data point" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1", explosion: 25,
                                data_points: [{ index: 0, explosion: 50 }] }])
    xlsx_path = File.join(Dir.tmpdir, "ser_exp_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:explosion val="25"/>}, xml)
    assert_match(%r{<c:dPt><c:idx val="0"/><c:explosion val="50"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits xVal and yVal for scatter chart series" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :scatter,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1" }])
    xlsx_path = File.join(Dir.tmpdir, "scatter_xy_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:xVal><c:numRef><c:f>Sheet1!\$A\$1</c:f><c:numCache>}, xml)
    assert_match(%r{<c:yVal><c:numRef><c:f>Sheet1!\$B\$1</c:f><c:numCache>}, xml)
    assert_no_match(/<c:cat>/, xml)
    assert_no_match(/<c:val>/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits error bars on series" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { direction: "y", bar_type: "both",
                                              value_type: "fixedVal", no_end_cap: true, value: 5 } }])
    xlsx_path = File.join(Dir.tmpdir, "errbars_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:errBars>/, xml)
    assert_match(%r{<c:errDir val="y"/>}, xml)
    assert_match(%r{<c:errBarType val="both"/>}, xml)
    assert_match(%r{<c:errValType val="fixedVal"/>}, xml)
    assert_match(%r{<c:noEndCap val="1"/>}, xml)
    assert_match(%r{<c:val val="5"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits error bars spPr with line_color, line_width, and line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { direction: "y", bar_type: "both", value_type: "fixedVal", value: 5, line: { color: "00FF00", width: 1.5, dash: :large_dash } } }])
    xlsx_path = File.join(Dir.tmpdir, "errbars_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:errBars>/, xml)
    assert_match(%r{<c:spPr>.*<a:ln w="19050">.*<a:solidFill>.*<a:srgbClr val="00FF00"/>.*</a:solidFill>.*<a:prstDash val="lgDash"/>.*</a:ln>.*</c:spPr>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits custom error bars with plus and minus references" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("B1", 0.5)
    writer.set_cell("C1", 0.3)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { direction: "y", bar_type: "both",
                                              value_type: "cust",
                                              plus: "Sheet1!$B$1",
                                              minus: "Sheet1!$C$1" } }])
    xlsx_path = File.join(Dir.tmpdir, "errbars_cust_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:errValType val="cust"/>}, xml)
    assert_match(%r{<c:plus><c:numRef><c:f>Sheet1!\$B\$1</c:f></c:numRef></c:plus>}, xml)
    assert_match(%r{<c:minus><c:numRef><c:f>Sheet1!\$C\$1</c:f></c:numRef></c:minus>}, xml)
    assert_no_match(/<c:val val=/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits per-series shape on bar chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :bar3d,
                     series: [{ values: "Sheet1!$A$1", shape: "cone" },
                              { values: "Sheet1!$A$2", shape: "pyramid" }])
    xlsx_path = File.join(Dir.tmpdir, "ser_shape_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    ser_blocks = xml.scan(%r{<c:ser>.*?</c:ser>}m)
    assert_equal(2, ser_blocks.size)
    assert_match(%r{<c:shape val="cone"/>}, ser_blocks[0])
    assert_match(%r{<c:shape val="pyramid"/>}, ser_blocks[1])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits multiple errBars for x and y directions on scatter chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("B1", 2)
    writer.add_chart(type: :scatter,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1",
                                error_bars: [
                                  { direction: "x", bar_type: "both", value_type: "fixedVal", value: 0.5 },
                                  { direction: "y", bar_type: "both", value_type: "fixedVal", value: 1.0 }
                                ] }])
    xlsx_path = File.join(Dir.tmpdir, "multi_errbar_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_equal(2, xml.scan("<c:errBars>").size)
    assert_match(%r{<c:errDir val="x"/>}, xml)
    assert_match(%r{<c:errDir val="y"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits per-series data labels" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                data_labels: { show_value: true, position: "outEnd" } },
                              { values: "Sheet1!$A$2" }],
                     data_labels: { show_category_name: true })
    xlsx_path = File.join(Dir.tmpdir, "ser_dlbl_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:ser><c:idx val="0"/>.*<c:dLbls>.*<c:dLblPos val="outEnd"/>.*<c:showVal val="1"/>.*</c:dLbls>}m, xml)
    assert_match(%r{<c:ser><c:idx val="1"/>.*<c:dLbls>.*<c:showCatName val="1"/>.*</c:dLbls>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis font properties in txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { font: { size: 12, bold: true, color: "FF0000", name: "Arial" } },
                     value_axis: { font: { size: 10, italic: true } })
    xlsx_path = File.join(Dir.tmpdir, "axfont_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:txPr>.*<a:defRPr sz="1200" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr>.*</c:txPr>.*</c:catAx>}m, xml)
    assert_match(%r{<c:valAx>.*<c:txPr>.*<a:defRPr sz="1000" i="1"/>.*</c:txPr>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits title overlay on chart title" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Test", overlay: true },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_path = File.join(Dir.tmpdir, "title_ov_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title>.*<c:overlay val="1"/>.*</c:title>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits custom series order" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", order: 5 }])
    xlsx_path = File.join(Dir.tmpdir, "ser_order_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:ser><c:idx val="0"/><c:order val="5"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits bubbleSize ref on bubble chart series" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bubble,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1",
                                bubble_sizes: "Sheet1!$C$1" }])
    xlsx_path = File.join(Dir.tmpdir, "bub_size_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:bubbleSize><c:numRef><c:f>Sheet1!\$C\$1</c:f><c:numCache>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dropLines and hiLowLines on line chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     drop_lines: true, high_low_lines: true)
    xlsx_path = File.join(Dir.tmpdir, "drop_hilow_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dropLines/>}, xml)
    assert_match(%r{<c:hiLowLines/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dropLines spPr with line_color, line_width, and line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     drop_lines: { line: { color: "0000FF", width: 1.0, dash: :system_dot } })
    xlsx_path = File.join(Dir.tmpdir, "drop_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dropLines><c:spPr>.*<a:ln w="12700">.*<a:solidFill>.*<a:srgbClr val="0000FF"/>.*</a:solidFill>.*<a:prstDash val="sysDot"/>.*</a:ln>.*</c:spPr></c:dropLines>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits hiLowLines spPr with line_color, line_width, and line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     high_low_lines: { line: { color: "CC0000", width: 0.5, dash: :dot } })
    xlsx_path = File.join(Dir.tmpdir, "hilow_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:hiLowLines><c:spPr>.*<a:ln w="6350">.*<a:solidFill>.*<a:srgbClr val="CC0000"/>.*</a:solidFill>.*<a:prstDash val="dot"/>.*</a:ln>.*</c:spPr></c:hiLowLines>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits serLines on stacked bar chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     grouping: "stacked",
                     series: [{ values: "Sheet1!$A$1" }],
                     series_lines: true)
    xlsx_path = File.join(Dir.tmpdir, "ser_lines_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:serLines/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits serLines spPr with line_color, line_width, and line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     grouping: "stacked",
                     series: [{ values: "Sheet1!$A$1" }],
                     series_lines: { line: { color: "999999", width: 0.75, dash: :large_dash } })
    xlsx_path = File.join(Dir.tmpdir, "ser_lines_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:serLines><c:spPr>.*<a:ln w="9525">.*<a:solidFill>.*<a:srgbClr val="999999"/>.*</a:solidFill>.*<a:prstDash val="lgDash"/>.*</a:ln>.*</c:spPr></c:serLines>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits bandFmts on surface chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     band_formats: [{ index: 0, fill: { color: "FF0000" } },
                                    { index: 1, fill: { color: "00FF00" } }])
    xlsx_path = File.join(Dir.tmpdir, "band_fmts_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:bandFmts>.*<c:bandFmt><c:idx val="0"/><c:spPr><a:solidFill>.*<a:srgbClr val="FF0000"/>.*</a:solidFill></c:spPr></c:bandFmt>.*<c:bandFmt><c:idx val="1"/><c:spPr><a:solidFill>.*<a:srgbClr val="00FF00"/>.*</a:solidFill></c:spPr></c:bandFmt>.*</c:bandFmts>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits bandFmt with line styling" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     band_formats: [{ index: 0, fill: { color: "AABBCC" }, line: { color: "112233", width: 2.0, dash: :dash } }])
    xlsx_path = File.join(Dir.tmpdir, "band_fmts_line_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:bandFmt><c:idx val="0"/><c:spPr><a:solidFill>.*<a:srgbClr val="AABBCC"/>.*</a:solidFill><a:ln w="25400">.*<a:solidFill>.*<a:srgbClr val="112233"/>.*</a:solidFill>.*<a:prstDash val="dash"/>.*</a:ln></c:spPr></c:bandFmt>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits ofPieChart with splitType and secondPieSize" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :of_pie,
                     of_pie_type: "bar",
                     split_type: "pos",
                     split_position: 3,
                     second_pie_size: 75,
                     gap_width: 100,
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "of_pie_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:ofPieChart><c:ofPieType val="bar"/>}, xml)
    assert_match(%r{<c:splitType val="pos"/>}, xml)
    assert_match(%r{<c:splitPos val="3"/>}, xml)
    assert_match(%r{<c:secondPieSize val="75"/>}, xml)
    assert_match(%r{<c:gapWidth val="100"/>}, xml)
    assert_no_match(/<c:axId/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits custSplit with secondPiePt elements on ofPieChart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.set_cell("A3", 30)
    writer.set_cell("A4", 40)
    writer.add_chart(type: :of_pie,
                     of_pie_type: "pie",
                     split_type: "cust",
                     custom_split: [1, 3],
                     series: [{ values: "Sheet1!$A$1:$A$4" }])
    xlsx_path = File.join(Dir.tmpdir, "cust_split_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:splitType val="cust"/>}, xml)
    assert_match(%r{<c:custSplit><c:secondPiePt val="1"/><c:secondPiePt val="3"/></c:custSplit>}, xml)
    assert_no_match(/<c:splitPos/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits upDownBars with gapWidth on line chart" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { gap_width: 150 })
    xlsx_path = File.join(Dir.tmpdir, "updown_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits upDownBars with up_bars and down_bars spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { gap_width: 100, up_bars: { fill: { color: "00FF00" }, line: { color: "008000", width: 1.0 } }, down_bars: { fill: { color: "FF0000" }, line: { color: "800000", width: 0.5 } } })
    xlsx_path = File.join(Dir.tmpdir, "updown_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:upBars><c:spPr>.*<a:solidFill>.*<a:srgbClr val="00FF00"/>.*</a:solidFill>.*<a:ln w="12700">.*<a:solidFill>.*<a:srgbClr val="008000"/>.*</a:solidFill>.*</a:ln>.*</c:spPr></c:upBars>}m, xml)
    assert_match(%r{<c:downBars><c:spPr>.*<a:solidFill>.*<a:srgbClr val="FF0000"/>.*</a:solidFill>.*<a:ln w="6350">.*<a:solidFill>.*<a:srgbClr val="800000"/>.*</a:solidFill>.*</a:ln>.*</c:spPr></c:downBars>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits tickLblSkip and tickMarkSkip on cat axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { tick_label_skip: 2, tick_mark_skip: 3 })
    xlsx_path = File.join(Dir.tmpdir, "tick_skip_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:tickLblSkip val="2"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:catAx>.*<c:tickMarkSkip val="3"/>.*</c:catAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits lblOffset and noMultiLvlLbl on cat axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { label_offset: 50, no_multi_level_labels: true })
    xlsx_path = File.join(Dir.tmpdir, "lbl_offset_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:lblOffset val="50"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:catAx>.*<c:noMultiLvlLbl val="1"/>.*</c:catAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits auto and lblAlgn on cat axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { auto: true, label_alignment: "ctr" })
    xlsx_path = File.join(Dir.tmpdir, "auto_lblalgn_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:auto val="1"/>.*</c:catAx>}m, xml)
    assert_match(%r{<c:catAx>.*<c:lblAlgn val="ctr"/>.*</c:catAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dispUnits with builtInUnit on val axis" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { display_units: "thousands" })
    xlsx_path = File.join(Dir.tmpdir, "disp_units_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:valAx>.*<c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>.*</c:valAx>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dispUnitsLbl with spPr and txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { display_units: { built_in_unit: "thousands", label: { fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5, dash: :dash }, font: { size: 10, bold: true, color: "FF0000" } } } })
    xlsx_path = File.join(Dir.tmpdir, "disp_units_lbl_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:dispUnitsLbl>/, xml)
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>}, xml)
    assert_match(/<a:defRPr sz="1000" b="1">/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dispUnitsLbl with no_fill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { display_units: { built_in_unit: "thousands", label: { fill: { none: true } } } })
    xlsx_path = File.join(Dir.tmpdir, "disp_units_lbl_nofill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dispUnitsLbl><c:spPr><a:noFill/></c:spPr></c:dispUnitsLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt elements for series data_points" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.set_cell("A3", 30)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$3",
                                data_points: [{ index: 0, fill: { color: "FF0000" } },
                                              { index: 1, fill: { color: "00FF00" } },
                                              { index: 2, fill: { color: "0000FF" } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>}, xml)
    assert_match(%r{<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr></c:dPt>}, xml)
    assert_match(%r{<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></c:spPr></c:dPt>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt with line_color and line_width" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, fill: { color: "FF0000" }, line: { color: "000000", width: 2 } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_ln_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr></c:dPt>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt with no_line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, fill: { color: "FF0000" }, line: { none: true } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_nln_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt with marker symbol and size" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, marker: { symbol: "diamond", size: 8 } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_mkr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="0"/><c:marker><c:symbol val="diamond"/><c:size val="8"/></c:marker></c:dPt>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt marker with fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0,
                                                marker: { symbol: "square", size: 6, fill: { color: "00FF00" }, line: { color: "0000FF", width: 1.5 } } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_mkr_sp_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:marker><c:symbol val="square"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt marker with noFill and noLine" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, marker: { symbol: "circle", fill: { none: true }, line: { none: true } } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_mkr_nf_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:marker><c:symbol val="circle"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:marker>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt marker with line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0,
                                                marker: { symbol: "triangle", line: { color: "FF0000", dash: :dash } } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_mkr_ld_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt with invertIfNegative" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", -5)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 1, invert_if_negative: true, fill: { color: "FF0000" } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_iin_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="1"/><c:invertIfNegative val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dPt with bubble3D" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("B1", 20)
    writer.set_cell("C1", 5)
    writer.add_chart(type: :bubble,
                     series: [{ categories: "Sheet1!$A$1",
                                values: "Sheet1!$B$1",
                                bubble_sizes: "Sheet1!$C$1",
                                data_points: [{ index: 0, bubble_3d: true, fill: { color: "FF0000" } }] }])
    xlsx_path = File.join(Dir.tmpdir, "dpt_b3d_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dPt><c:idx val="0"/><c:bubble3D val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with custom text" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0, text: "Custom Label" }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_tx_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLbl><c:idx val="0"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Custom Label</a:t></a:r></a:p></c:rich></c:tx></c:dLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with delete flag" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 1, delete: true }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_delete_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLbl><c:idx val="1"/><c:delete val="1"/></c:dLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with numFmt" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0,
                                               number_format: { format_code: "0.00%", source_linked: true } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_numfmt_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLbl><c:idx val="0"/><c:numFmt formatCode="0\.00%" sourceLinked="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with separator" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0, separator: " - " }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_sep_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:separator> - </c:separator></c:dLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with spPr fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true, labels: [{ index: 0,
                                                                 fill: { color: "AABB00" },
                                                                 line: { color: "112233", width: 1.5 } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="AABB00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln></c:spPr>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl with font" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0,
                                               font: { size: 14, bold: true, color: "FF0000" } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    xlsx_path = File.join(Dir.tmpdir, "dlbl_font_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:txPr>.*<a:defRPr sz="1400" b="1">.*<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendline element in series" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                trendlines: { type: "poly", order: 3, forward: 2.5,
                                              display_r_squared: true, display_equation: true,
                                              name: "MyTrend" } }])
    xlsx_path = File.join(Dir.tmpdir, "trendline_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:trendline>/, xml)
    assert_match(%r{<c:name>MyTrend</c:name>}, xml)
    assert_match(%r{<c:trendlineType val="poly"/>}, xml)
    assert_match(%r{<c:order val="3"/>}, xml)
    assert_match(%r{<c:forward val="2\.5"/>}, xml)
    assert_match(%r{<c:dispRSqr val="1"/>}, xml)
    assert_match(%r{<c:dispEq val="1"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendline spPr with line_color, line_width, and line_dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                trendlines: { type: "linear", line: { color: "FF0000", width: 2.0, dash: :dash } } }])
    xlsx_path = File.join(Dir.tmpdir, "trendline_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:trendline>/, xml)
    assert_match(%r{<c:spPr>.*<a:ln w="25400">.*<a:solidFill>.*<a:srgbClr val="FF0000"/>.*</a:solidFill>.*<a:prstDash val="dash"/>.*</a:ln>.*</c:spPr>}m, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendlineLbl with numFmt" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear", display_equation: true,
                                              label: { number_format: "0.00%" } } }])
    xlsx_path = File.join(Dir.tmpdir, "trendline_lbl_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:trendlineLbl><c:numFmt formatCode="0\.00%" sourceLinked="0"/></c:trendlineLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendlineLbl with spPr and txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear", display_equation: true, label: { number_format: "0.00%", fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5, dash: :dash }, font: { size: 10, bold: true, color: "FF0000" } } } }])
    xlsx_path = File.join(Dir.tmpdir, "trendline_lbl_sppr_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:trendlineLbl>/, xml)
    assert_match(/<c:numFmt formatCode="0\.00%"/, xml)
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>}, xml)
    assert_match(/<a:defRPr sz="1000" b="1">/, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendlineLbl with no_fill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear", display_equation: true, label: { fill: { none: true } } } }])
    xlsx_path = File.join(Dir.tmpdir, "trendline_lbl_nofill_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:trendlineLbl><c:spPr><a:noFill/></c:spPr></c:trendlineLbl>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits multiple trendlines via trendlines array" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 4)
    writer.set_cell("A3", 9)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$3",
                                trendlines: [
                                  { type: "linear", name: "Linear" },
                                  { type: "poly", order: 2, name: "Quadratic" }
                                ] }])
    xlsx_path = File.join(Dir.tmpdir, "multi_trendline_#{Process.pid}.xlsx")
    writer.write(xlsx_path)
    xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_equal(2, xml.scan("<c:trendline>").size)
    assert_match(%r{<c:trendlineType val="linear"/>}, xml)
    assert_match(%r{<c:trendlineType val="poly"/>}, xml)
    assert_match(%r{<c:name>Linear</c:name>}, xml)
    assert_match(%r{<c:name>Quadratic</c:name>}, xml)
    assert_match(%r{<c:order val="2"/>}, xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with inner_shadow emits a:effectLst with a:innerShdw" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "InnerShadow",
                     inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 5_400_000, color: "FF0000" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-inner-shadow", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:innerShdw blurRad="63500" dist="25400" dir="5400000"><a:srgbClr val="FF0000"/></a:innerShdw></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with both outer_shadow and inner_shadow emits both in a:effectLst" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "BothShadows",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" },
                     inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 5_400_000, color: "FF0000" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-both-shadow", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:innerShdw.*</a:innerShdw><a:outerShdw.*</a:outerShdw></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with glow emits a:effectLst with a:glow" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Glow",
                     glow: { rad: 101_600, color: "FF0000" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-glow", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:glow rad="101600"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with soft_edge emits a:effectLst with a:softEdge" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "SoftEdge",
                     soft_edge: { rad: 63_500 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-softedge", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:softEdge rad="63500"/></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with reflection emits a:effectLst with a:reflection" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Reflect",
                     reflection: { blur_rad: 6_350, st_a: 52_000, end_a: 300, dist: 0, dir: 5_400_000,
                                   sy: -100_000, algn: "bl", rot_with_shape: false })

    xlsx_tempfile = Tempfile.new(["xlsxrb-reflect", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:reflection blurRad="6350" stA="52000" endA="300" dist="0" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with blur emits a:effectLst with a:blur" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Blur",
                     blur: { rad: 50_800, grow: false })

    xlsx_tempfile = Tempfile.new(["xlsxrb-blur", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:effectLst><a:blur rad="50800" grow="0"/></a:effectLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with title as hash emits formatted chart title" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :bar,
                     title: { text: "My Chart", font: { bold: true, italic: true, size: 14, color: "FF0000", name: "Arial" } },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-chart-title", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1" i="1" sz="1400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>My Chart</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with title as plain string still works" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :bar, title: "Simple Title", series: [{ values: "Sheet1!$A$1:$A$1" }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-chart-plain", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Simple Title</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with series line_cap and line_join emits a:ln attributes" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                line: { color: "FF0000", width: 2, cap: :round, join: :round } }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-line-cap", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<a:ln w="25400" cap="rnd">/, chart_xml)
    assert_match(%r{<a:round/>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with series line_dash emits a:prstDash in a:ln" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                line: { color: "FF0000", dash: :dash } }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-serdash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:prstDash val="dash"/>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with series no_fill and no_line emits a:noFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :scatter,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                fill: { none: true },
                                line: { none: true } }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-sernofill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with per-series smooth emits c:smooth inside c:ser" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2", smooth: true }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-sersmooth", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:smooth val="1"/></c:ser>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font strike emits strike attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Struck",
                     text_font: { strike: "sngStrike" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-strike", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr strike="sngStrike"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font underline emits u attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Underlined",
                     text_font: { underline: "sng" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-underline", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr u="sng"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font baseline emits baseline attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Super",
                     text_font: { baseline: 30_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-baseline", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr baseline="30000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font spacing emits spc attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Spaced",
                     text_font: { spacing: 200 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-spacing", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr spc="200"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font cap emits cap attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "AllCaps",
                     text_font: { cap: "all" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-cap", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr cap="all"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_align emits a:pPr algn attribute" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Centered",
                     text_align: "ctr")

    xlsx_tempfile = Tempfile.new(["xlsxrb-align", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr algn="ctr"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font_align emits fontAlgn attribute on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "FontAlign",
                     text_font_align: "ctr")

    xlsx_tempfile = Tempfile.new(["xlsxrb-fontalign", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr fontAlgn="ctr"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_def_tab_sz emits defTabSz attribute on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Tabs",
                     text_def_tab_sz: 914_400)

    xlsx_tempfile = Tempfile.new(["xlsxrb-deftabsz", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr defTabSz="914400"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font lang emits lang attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Hello",
                     text_font: { lang: "en-US" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-lang", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr lang="en-US"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_vertical emits vert attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Vertical",
                     text_vertical: "vert")

    xlsx_tempfile = Tempfile.new(["xlsxrb-vert", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr vert="vert"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_insets emits lIns tIns rIns bIns on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Padded",
                     text_insets: { left: 91_440, top: 45_720, right: 91_440, bottom: 45_720 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-insets", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/lIns="91440"/, drawing_xml)
    assert_match(/tIns="45720"/, drawing_xml)
    assert_match(/rIns="91440"/, drawing_xml)
    assert_match(/bIns="45720"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font ea_font emits a:ea element in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "CJK",
                     text_font: { ea_font: "MS Gothic" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-ea", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr><a:ea typeface="MS Gothic"/></a:rPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font cs_font emits a:cs element in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Complex",
                     text_font: { cs_font: "Arabic Typesetting" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-cs", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr><a:cs typeface="Arabic Typesetting"/></a:rPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font sym_font emits a:sym element in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Symbols",
                     text_font: { sym_font: "Wingdings" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-sym", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr><a:sym typeface="Wingdings"/></a:rPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font line_color emits a:ln inside a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Outline",
                     text_font: { line_color: "FF0000", line_width: 12_700 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-textln", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr>.*<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>.*</a:rPr>}m, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font u_fill_tx emits a:uFillTx in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "UFT",
                     text_font: { underline: "sng", u_fill_tx: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-ufilltx", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:uFillTx/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font u_ln_tx emits a:uLnTx in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "ULT",
                     text_font: { underline: "sng", u_ln_tx: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-ulntx", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:uLnTx/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font outer_shadow emits a:effectLst in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "TextShadow",
                     text_font: { bold: true, outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-rpreffect", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr b="1"><a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:rPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font highlight emits a:highlight element in a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Highlighted",
                     text_font: { highlight: "FFFF00" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-hl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_rot emits rot attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Rotated",
                     text_rot: 2_700_000)

    xlsx_tempfile = Tempfile.new(["xlsxrb-rot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr rot="2700000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_indent emits marL marR indent attributes on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Indented",
                     text_indent: { left: 457_200, right: 228_600, indent: -114_300 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-indent", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr marL="457200" marR="228600" indent="-114300"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font kern emits kern attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Kerned",
                     text_font: { kern: 1200 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-kern", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr kern="1200"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_anchor_ctr emits anchorCtr attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Centered",
                     text_anchor_ctr: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-actr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr anchorCtr="1"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spacing emits spcBef and spcAft in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Spaced",
                     text_spacing: { before: 600, after: 400 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-spc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr><a:spcBef><a:spcPts val="600"/></a:spcBef><a:spcAft><a:spcPts val="400"/></a:spcAft></a:pPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spacing line emits lnSpc in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "LineSpaced",
                     text_spacing: { line: 1200 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-lnspc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr><a:lnSpc><a:spcPts val="1200"/></a:lnSpc></a:pPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spacing line_pct emits spcPct in lnSpc" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "PctLine",
                     text_spacing: { line_pct: 150_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-lnspcpct", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spacing before_pct and after_pct emits spcPct in spcBef and spcAft" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "PctSpacing",
                     text_spacing: { before_pct: 50_000, after_pct: 100_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-spcpct", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:spcBef><a:spcPct val="50000"/></a:spcBef>}, drawing_xml)
    assert_match(%r{<a:spcAft><a:spcPct val="100000"/></a:spcAft>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_horz_overflow emits horzOverflow attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Overflow",
                     text_horz_overflow: "overflow")

    xlsx_tempfile = Tempfile.new(["xlsxrb-hovf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr horzOverflow="overflow"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_num_col emits numCol attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Columns",
                     text_num_col: 2)

    xlsx_tempfile = Tempfile.new(["xlsxrb-numcol", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/numCol="2"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spc_col emits spcCol attribute on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "ColSpacing",
                     text_spc_col: 457_200)

    xlsx_tempfile = Tempfile.new(["xlsxrb-spccol", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/spcCol="457200"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_rtl_col emits rtlCol on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "RTL", text_rtl_col: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-rtlcol", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/rtlCol="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_from_word_art emits fromWordArt on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "WA", text_from_word_art: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-fwa", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/fromWordArt="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_upright emits upright on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Up", text_upright: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-upright", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/upright="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_compat_ln_spc emits compatLnSpc on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Compat", text_compat_ln_spc: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-cls", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/compatLnSpc="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_spc_first_last_para emits spcFirstLastPara on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "First",
                     text_spc_first_last_para: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-sflp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:bodyPr spcFirstLastPara="1"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_rtl emits rtl attribute on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "RTL",
                     text_rtl: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-rtl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr rtl="1"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_ea_ln_brk emits eaLnBrk on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "EA", text_ea_ln_brk: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-ealnbrk", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/eaLnBrk="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_latin_ln_brk emits latinLnBrk on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Latin", text_latin_ln_brk: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-latinlnbrk", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/latinLnBrk="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_hanging_punct emits hangingPunct on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Hang", text_hanging_punct: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-hangpunct", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/hangingPunct="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_tab_stops emits a:tabLst in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Tabs",
                     text_tab_stops: [{ pos: 914_400, align: "l" }, { pos: 1_828_800, align: "r" }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-tabs", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:tabLst><a:tab pos="914400" algn="l"/><a:tab pos="1828800" algn="r"/></a:tabLst>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet none emits a:buNone in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "NoBullet",
                     text_bullet: { type: "none" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-bunone", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr><a:buNone/></a:pPr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet char emits a:buChar in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Bullet",
                     text_bullet: { type: "char", char: "\u2022" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-buchar", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:buChar char="/, drawing_xml.force_encoding("UTF-8"))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet auto emits a:buAutoNum in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Numbered",
                     text_bullet: { type: "auto", auto_type: "arabicPeriod", start_at: 5 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-buauto", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:buAutoNum type="arabicPeriod" startAt="5"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_level emits lvl attribute on a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Level2",
                     text_level: 2)

    xlsx_tempfile = Tempfile.new(["xlsxrb-lvl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:pPr lvl="2"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet font emits a:buFont in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "FontBullet",
                     text_bullet: { type: "char", char: "\u2022", font: "Wingdings" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-bufont", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:buFont typeface="Wingdings"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet size_pts emits a:buSzPts in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "BigBullet",
                     text_bullet: { type: "char", char: "-", size_pts: 1400 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-buszpts", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:buSzPts val="1400"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet size_pct emits a:buSzPct in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "PctBullet",
                     text_bullet: { type: "char", char: "-", size_pct: 150_000 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-buszpct", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:buSzPct val="150000"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_bullet color emits a:buClr in a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "ColorBullet",
                     text_bullet: { type: "char", char: "-", color: "FF0000" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-buclr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:buClr><a:srgbClr val="FF0000"/></a:buClr>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_force_aa emits forceAA on a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "AA", text_force_aa: true)

    xlsx_tempfile = Tempfile.new(["xlsxrb-forceaa", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/forceAA="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_warp emits a:prstTxWarp in a:bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Warped",
                     text_warp: { preset: "textWave1" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-warp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font no_proof emits noProof on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "NP",
                     text_font: { no_proof: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-noproof", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/noProof="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font normalize_h emits normalizeH on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "NH",
                     text_font: { normalize_h: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-normh", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/normalizeH="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font kumimoji emits kumimoji on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "KM",
                     text_font: { kumimoji: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-kumi", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/kumimoji="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font dirty emits dirty on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "D",
                     text_font: { dirty: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-dirty", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/dirty="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font smt_clean emits smtClean on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "SC",
                     text_font: { smt_clean: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-smtclean", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/smtClean="1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font bmk emits bmk on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "BM",
                     text_font: { bmk: "bookmark1" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-bmk", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/bmk="bookmark1"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_end_para_rpr emits a:endParaRPr element" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "EPR",
                     text_end_para_rpr: { lang: "en-US", size: 1100 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-endpararpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:endParaRPr[^>]*lang="en-US"/, drawing_xml)
    assert_match(/<a:endParaRPr[^>]*sz="1100"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_end_para_rpr with children emits full a:endParaRPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "EPR2",
                     text_end_para_rpr: { lang: "en-US", name: "Arial", bold: true })

    xlsx_tempfile = Tempfile.new(["xlsxrb-endpararpr2", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:endParaRPr[^>]*b="1"[^>]*lang="en-US"/, drawing_xml)
    assert_match(%r{<a:endParaRPr[^/]*>.*<a:latin typeface="Arial"/>.*</a:endParaRPr>}m, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_def_rpr emits a:defRPr inside a:pPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "DR",
                     text_def_rpr: { lang: "en-US", size: 1100 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-defrpr", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(/<a:pPr>.*<a:defRPr[^>]*lang="en-US"/m, drawing_xml)
    assert_match(/<a:defRPr[^>]*sz="1100"/, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_paragraphs generates multiple a:p elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text_paragraphs: [
                       { text: "First", font: { bold: true } },
                       { text: "Second", align: "ctr" },
                       { text: "Third" }
                     ])

    xlsx_tempfile = Tempfile.new(["xlsxrb-multipara", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:p><a:r><a:rPr b="1"/><a:t>First</a:t></a:r></a:p>}, drawing_xml)
    assert_match(%r{<a:p><a:pPr algn="ctr"/><a:r><a:t>Second</a:t></a:r></a:p>}, drawing_xml)
    assert_match(%r{<a:p><a:r><a:t>Third</a:t></a:r></a:p>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_paragraphs runs generates multiple a:r elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text_paragraphs: [
                       { runs: [
                         { text: "Bold", font: { bold: true } },
                         { text: " Normal" },
                         { text: " Italic", font: { italic: true } }
                       ] }
                     ])

    xlsx_tempfile = Tempfile.new(["xlsxrb-multiruns", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:r><a:rPr b="1"/><a:t>Bold</a:t></a:r>}, drawing_xml)
    assert_match(%r{<a:r><a:t> Normal</a:t></a:r>}, drawing_xml)
    assert_match(%r{<a:r><a:rPr i="1"/><a:t> Italic</a:t></a:r>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_shape with text_font alt_lang emits altLang attribute on a:rPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", text: "Alt",
                     text_font: { lang: "en-US", alt_lang: "ja-JP" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-altlang", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:rPr lang="en-US" altLang="ja-JP"/>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "add_chart with cat_axis_label_rotation emits txPr with rot on catAx" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { label_rotation: -45 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-axis-rot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:txPr><a:bodyPr rot="-2700000"/>.*</c:catAx>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes plot area line color and width" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { line: { color: "0000FF", width: 1 } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-plot-line", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:plotArea>.*<c:spPr>.*<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>.*</c:spPr>.*</c:plotArea>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes plot area line dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { line: { color: "0000FF", dash: :dash } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-pa-ld", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:plotArea>.*<c:spPr>.*<a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/></a:ln>.*</c:spPr>.*</c:plotArea>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes plot area noFill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { fill: { none: true } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-pa-nf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:plotArea>.*<c:spPr><a:noFill/></c:spPr>.*</c:plotArea>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes axis line color and width" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { line: { color: "FF0000", width: 2 } },
                     value_axis: { line: { color: "00FF00", width: 1 } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-axis-line", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>.*</c:catAx>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></c:spPr>.*</c:valAx>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes axis line dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { line: { color: "FF0000", dash: :dot } },
                     value_axis: { line: { color: "00FF00", dash: :dash_dot } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-ax-ld", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dot"/></a:ln></c:spPr>.*</c:catAx>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="dashDot"/></a:ln></c:spPr>.*</c:valAx>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes per-point data labels" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.set_cell("B2", 20)
    writer.add_chart(type: :pie,
                     series: [{ categories: "Sheet1!A1:A2", values: "Sheet1!B1:B2" }],
                     data_labels: { show_value: true, labels: [{ index: 0, show_percent: true, position: "bestFit" },
                                                               { index: 1, show_category_name: true }] })

    xlsx_tempfile = Tempfile.new(["xlsxrb-dlbl", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLbl><c:idx val="0"/><c:dLblPos val="bestFit"/><c:showPercent val="1"/></c:dLbl>}, chart_xml)
    assert_match(%r{<c:dLbl><c:idx val="1"/><c:showCatName val="1"/></c:dLbl>}, chart_xml)
    assert_match(%r{<c:showVal val="1"/>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes chart wall and floor" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     view_3d: { rotation_x: 15, rotation_y: 20 },
                     floor: { fill: { color: "FF0000" } },
                     back_wall: { fill: { color: "00FF00" }, line: { color: "0000FF", width: 1 } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-wall", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:floor><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:floor>}, chart_xml)
    assert_match(%r{<c:backWall><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr></c:backWall>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes schemeClr for shape fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(fill_color: { scheme: "accent1" }, line_color: { scheme: "dk1" })

    xlsx_tempfile = Tempfile.new(["xlsxrb-scheme", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    drawing_xml = read_xml_from_xlsx(xlsx_path, "xl/drawings/drawing1.xml")
    assert_match(%r{<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>}, drawing_xml)
    assert_match(%r{<a:ln[^>]*><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:ln>}, drawing_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes schemeClr for chart series fill" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1", fill: { color: { scheme: :accent2 } } }])

    xlsx_tempfile = Tempfile.new(["xlsxrb-scheme-chart", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes legend font" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     legend: { position: "b", font: { size: 12, bold: true, color: "FF0000" } })

    xlsx_tempfile = Tempfile.new(["xlsxrb-legend-font", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legend>.*<c:txPr>.*<a:defRPr sz="1200" b="1">.*<a:solidFill>.*FF0000.*</a:solidFill>.*</a:defRPr>.*</c:txPr>.*</c:legend>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "writes dateAx with time units" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "2024-01-01")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :line,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { type: :date, base_time_unit: "months", major_time_unit: "months", major_unit: 1 })

    xlsx_tempfile = Tempfile.new(["xlsxrb-dateax", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:dateAx>/, chart_xml)
    assert_match(%r{<c:baseTimeUnit val="months"/>}, chart_xml)
    assert_match(%r{<c:majorTimeUnit val="months"/>}, chart_xml)
    assert_match(%r{<c:majorUnit val="1"/>}, chart_xml)
    assert_no_match(/<c:catAx>/, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits numCache and strCache for chart refs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Jan")
    writer.set_cell("A2", "Feb")
    writer.set_cell("A3", "Mar")
    writer.set_cell("B1", 10)
    writer.set_cell("B2", 20)
    writer.set_cell("B3", 30)
    writer.set_cell("C1", "Sales")
    writer.add_chart(type: :bar, series: [
                       { name: "Sheet1!$C$1", categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$B$1:$B$3" }
                     ])
    xlsx_tempfile = Tempfile.new(["xlsxrb-cache", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")

    # numCache for val_ref
    assert_match(%r{<c:numCache>.*<c:formatCode>General</c:formatCode>.*<c:ptCount val="3"/>}m, chart_xml)
    assert_match(%r{<c:pt idx="0"><c:v>10</c:v></c:pt>}, chart_xml)
    assert_match(%r{<c:pt idx="2"><c:v>30</c:v></c:pt>}, chart_xml)

    # strCache for cat_ref
    assert_match(%r{<c:strCache>.*<c:ptCount val="3"/>}m, chart_xml)
    assert_match(%r{<c:strCache>.*<c:pt idx="0"><c:v>Jan</c:v></c:pt>}m, chart_xml)
    assert_match(%r{<c:strCache>.*<c:pt idx="2"><c:v>Mar</c:v></c:pt>}m, chart_xml)

    # strCache for series name
    assert_match(%r{<c:tx><c:strRef><c:f>Sheet1!\$C\$1</c:f><c:strCache><c:ptCount val="1"/>.*Sales}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits numRef for xVal on scatter chart cat_ref" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1.5)
    writer.set_cell("A2", 2.5)
    writer.set_cell("B1", 10)
    writer.set_cell("B2", 20)
    writer.add_chart(type: :scatter, series: [
                       { categories: "Sheet1!$A$1:$A$2", values: "Sheet1!$B$1:$B$2" }
                     ])
    xlsx_tempfile = Tempfile.new(["xlsxrb-numxval", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:xVal><c:numRef><c:f>Sheet1!\$A\$1:\$A\$2</c:f><c:numCache>}, chart_xml)
    assert_no_match(/<c:xVal><c:strRef>/, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legend spPr with fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     legend: { position: "b", fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5 } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-legendsp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legend>.*<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legend manual layout with position coordinates" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     legend: { position: "b", layout: { x: 0.1, y: 0.8, width: 0.8, height: 0.15 } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-legendlayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:layout><c:manualLayout><c:x val="0.1"/><c:y val="0.8"/><c:w val="0.8"/><c:h val="0.15"/></c:manualLayout></c:layout>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dTable spPr and txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     data_table: { show_keys: true, fill: { color: "CCCCCC" }, line: { color: "333333", width: 0.5 }, font: { size: 9, bold: true, name: "Arial" } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-dtable-sp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(/<c:dTable>.*<c:spPr>/m, chart_xml)
    assert_match(%r{<c:dTable>.*<c:txPr>.*<a:defRPr sz="900" b="1">.*<a:latin typeface="Arial"/>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbls numFmt spPr and txPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.add_chart(type: :bar,
                     data_labels: { show_value: true, number_format: { format_code: "$#,##0", source_linked: true }, fill: { color: "FFFFCC" }, line: { color: "999999", width: 0.75 }, font: { size: 8, bold: true } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-dlbls-fmt", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:numFmt formatCode="\$#,##0" sourceLinked="1"/>}, chart_xml)
    assert_match(/<c:dLbls>.*<c:spPr>/m, chart_xml)
    assert_match(%r{<c:dLbls>.*<c:txPr>.*<a:defRPr sz="800" b="1"/>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title with font formatting" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", font: { bold: true, size: 14, name: "Arial" } } },
                     value_axis: { title: { text: "Value", font: { italic: true, color: "FF0000" } } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitle", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title>.*<a:rPr b="1" sz="1400">.*<a:latin typeface="Arial"/>.*<a:t>Category</a:t>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<a:rPr i="1">.*<a:srgbClr val="FF0000"/>.*<a:t>Value</a:t>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title spPr with fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", fill: { color: "FFEECC" }, line: { color: "CC6600", width: 0.5 } } },
                     value_axis: { title: { text: "Value", fill: { color: "EEFFEE" }, line: { color: "006600", width: 1.0 } } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitlesp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title>.*<c:overlay val="0"/><c:spPr><a:solidFill><a:srgbClr val="FFEECC"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="CC6600"/></a:solidFill></a:ln></c:spPr></c:title>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<c:overlay val="0"/><c:spPr><a:solidFill><a:srgbClr val="EEFFEE"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="006600"/></a:solidFill></a:ln></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits title spPr with line dash" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "My Chart", line: { color: "000000", dash: :dot } },
                     category_axis: { title: { text: "Category", line: { color: "FF0000", dash: :dash } } },
                     value_axis: { title: { text: "Value", line: { color: "00FF00", dash: :dash_dot } } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-titleld", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:chart>.*<c:title>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dot"/></a:ln></c:spPr></c:title>}m, chart_xml)
    assert_match(%r{<c:catAx>.*<c:title>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:title>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="dashDot"/></a:ln></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title noFill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", fill: { none: true } } },
                     value_axis: { title: { text: "Value", fill: { none: true } } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitlenf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title>.*<c:spPr><a:noFill/></c:spPr></c:title>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<c:spPr><a:noFill/></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart title styling from flat parameters" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Flat Styled", font: { bold: true, size: 14, color: "FF0000", name: "Arial" }, fill: { color: "FFFF00" }, line: { color: "000000", width: 1.0, dash: :dash } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-titleflat", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1" sz="1400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Flat Styled</a:t></a:r></a:p></c:rich></c:tx>}m, chart_xml)
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "flat title_no_fill emits noFill in title spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "NoFill Title", fill: { none: true } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-titlenf", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title>.*<c:spPr><a:noFill/></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title styling from flat parameters" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", font: { bold: true, size: 12, color: "0000FF", name: "Calibri" }, fill: { color: "EEEEFF" }, line: { color: "0000CC", width: 0.5, dash: :dot } } },
                     value_axis: { title: { text: "Value", font: { italic: true, size: 10 }, fill: { none: true } } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitleflat", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title>.*<a:rPr b="1" sz="1200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>.*<a:t>Category</a:t>}m, chart_xml)
    assert_match(%r{<c:catAx>.*<c:title>.*<c:spPr><a:solidFill><a:srgbClr val="EEEEFF"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="0000CC"/></a:solidFill><a:prstDash val="dot"/></a:ln></c:spPr></c:title>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<a:rPr i="1" sz="1000"/>.*<a:t>Value</a:t>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<c:spPr><a:noFill/></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis fill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { fill: { color: "F0F0F0" } },
                     value_axis: { fill: { color: "E0E0E0" } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axfill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:spPr><a:solidFill><a:srgbClr val="F0F0F0"/></a:solidFill></c:spPr>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:spPr><a:solidFill><a:srgbClr val="E0E0E0"/></a:solidFill></c:spPr>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis noFill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { fill: { none: true } },
                     value_axis: { fill: { none: true } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axnofill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:spPr><a:noFill/></c:spPr>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:spPr><a:noFill/></c:spPr>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits plot area manual layout" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     plot_area: { layout: { target: "inner", x: 0.1, y: 0.2, width: 0.7, height: 0.6 } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-palayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:x val="0.1"/><c:y val="0.2"/><c:w val="0.7"/><c:h val="0.6"/></c:manualLayout></c:layout>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits legend line_dash in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     legend: { position: "r", line: { color: "000000", dash: :dash } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-legdash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:legend>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits data table line_dash in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     data_table: { show_keys: true, line: { color: "999999", dash: :dot } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-dtdash", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dTable>.*<c:spPr><a:ln><a:solidFill><a:srgbClr val="999999"/></a:solidFill><a:prstDash val="dot"/></a:ln></c:spPr>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart title spPr with fill and line" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "My Chart", font: { bold: true }, fill: { color: "DDFFDD" }, line: { color: "008800", width: 1.0 } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-titlesp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title>.*<c:overlay val="0"/><c:spPr><a:solidFill><a:srgbClr val="DDFFDD"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="008800"/></a:solidFill></a:ln></c:spPr></c:title>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart printSettings with pageMargins" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: { page_margins: { bottom: 0.75, left: 0.7, right: 0.7, top: 0.75, header: 0.3, footer: 0.3 } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-printset", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:printSettings>.*<c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/>.*</c:printSettings>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart printSettings with pageSetup" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: { page_setup: { orientation: "landscape", paper_size: 1 } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-printset2", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:printSettings>.*<c:pageSetup[^/]*orientation="landscape"[^/]*/>.*</c:printSettings>}m, chart_xml)
    assert_match(%r{<c:pageSetup[^/]*paperSize="1"}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart printSettings with headerFooter" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: { header_footer: { odd_header: "&CHeader", odd_footer: "&CPage &P" } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-printset3", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:printSettings><c:headerFooter>.*<c:oddHeader>&amp;CHeader</c:oddHeader>.*<c:oddFooter>&amp;CPage &amp;P</c:oddFooter>.*</c:headerFooter>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits full chart printSettings with all sub-elements" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: {
                       header_footer: { odd_header: "&CTitle", odd_footer: "&CPage &P" },
                       page_margins: { bottom: 1.0, left: 0.5, right: 0.5, top: 1.0, header: 0.5, footer: 0.5 },
                       page_setup: { orientation: "portrait", paper_size: 9 }
                     })
    xlsx_tempfile = Tempfile.new(["xlsxrb-printsetfull", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:printSettings><c:headerFooter>.*</c:headerFooter><c:pageMargins[^/]*/>.*<c:pageSetup[^/]*/>.*</c:printSettings>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits dLbl layout with manual x and y offsets" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                data_labels: { show_value: true,
                                               labels: [{ index: 0, layout: { x: 0.05, y: -0.03 }, show_value: true }] } }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-dlbllayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:dLbl><c:idx val="0"/><c:layout><c:manualLayout><c:x val="0.05"/><c:y val="-0.03"/></c:manualLayout></c:layout>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits chart-level default font (chartSpace txPr)" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { font: { size: 12, bold: true, name: "Arial", color: "333333" } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-chartfont", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{</c:chart><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"><a:solidFill><a:srgbClr val="333333"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr/></a:p></c:txPr>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits title layout with manual positioning" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     title: { text: "My Chart", layout: { x: 0.1, y: 0.02, width: 0.8, height: 0.05 } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-titlelayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title>.*<c:layout><c:manualLayout><c:x val="0.1"/><c:y val="0.02"/><c:w val="0.8"/><c:h val="0.05"/></c:manualLayout></c:layout>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title layout with manual positioning" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { title: { text: "Categories", layout: { x: 0.3, y: 0.9 } } },
                     value_axis: { title: { text: "Values", layout: { x: 0.01, y: 0.4, width: 0.04, height: 0.3 } } })
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitlelayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title>.*<c:layout><c:manualLayout><c:x val="0.3"/><c:y val="0.9"/></c:manualLayout></c:layout>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title>.*<c:layout><c:manualLayout><c:x val="0.01"/><c:y val="0.4"/><c:w val="0.04"/><c:h val="0.3"/></c:manualLayout></c:layout>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits trendline label layout and custom text" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear",
                                              label: { text: "Trend Label",
                                                       layout: { x: 0.5, y: 0.3 } } } }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-tllayout", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:trendlineLbl><c:layout><c:manualLayout><c:x val="0.5"/><c:y val="0.3"/></c:manualLayout></c:layout><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Trend Label</a:t></a:r></a:p></c:rich></c:tx>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits error bar fill and noFill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { value_type: "fixedVal", value: 5, fill: { color: "FF0000" }, line: { color: "0000FF" } } }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-ebfill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits error bar noFill in spPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { value_type: "fixedVal", value: 5, fill: { none: true } } }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-ebnofill", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:spPr><a:noFill/></c:spPr>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits title rotation on chart title bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Rotated", rotation: -90 },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-titlerot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:title><c:tx><c:rich><a:bodyPr rot="-5400000"/><a:lstStyle/>}, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "emits axis title rotation on bodyPr" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", rotation: -90 } },
                     value_axis: { title: { text: "Value", rotation: 0 } },
                     series: [{ values: "Sheet1!$A$1" }])
    xlsx_tempfile = Tempfile.new(["xlsxrb-axtitlerot", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    chart_xml = read_xml_from_xlsx(xlsx_path, "xl/charts/chart1.xml")
    assert_match(%r{<c:catAx>.*<c:title><c:tx><c:rich><a:bodyPr rot="-5400000"/><a:lstStyle/>.*<a:t>Category</a:t>}m, chart_xml)
    assert_match(%r{<c:valAx>.*<c:title><c:tx><c:rich><a:bodyPr rot="0"/><a:lstStyle/>.*<a:t>Value</a:t>}m, chart_xml)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "write handles binary ASCII-8BIT encoded strings with multibyte characters in formulas and cell values" do
    korean_str = "한글".b
    korean_formula = 'IF(ROW()>5,"한글","영어")'.b
    sheet = Xlsxrb::Elements::Worksheet.new(
      name: "Sheet1",
      rows: [
        Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [
            Xlsxrb::Elements::Cell.fast_create(0, 0, korean_str, nil, Xlsxrb::Elements::Formula.new(expression: korean_formula), nil, nil, false)
          ]
        )
      ]
    )
    wb = Xlsxrb::Elements::Workbook.new(sheets: [sheet])
    out = Xlsxrb.write(wb)
    assert_not_nil(out)
    assert(out.bytesize.positive?)

    read_wb = Xlsxrb.load(StringIO.new(out))
    c = read_wb.sheet(0)["A1"]
    assert_equal("한글", c.value)
  end

  test "write_sheet_views omits tabSelected unless tab_selected is true" do
    buf = StringIO.new
    ws_writer = Xlsxrb::Ooxml::WorksheetWriter.new(buf)
    ws_writer.send(:write_sheet_views, freeze_pane: { row: 1, col: 0 })
    xml = buf.string
    assert_no_match(/tabSelected=/, xml)

    buf2 = StringIO.new
    ws_writer2 = Xlsxrb::Ooxml::WorksheetWriter.new(buf2)
    ws_writer2.send(:write_sheet_views, sheet_view: { tab_selected: true, top_left_cell: "C5", zoom_scale_normal: 100 })
    xml2 = buf2.string
    assert_match(/tabSelected="1"/, xml2)
    assert_match(/topLeftCell="C5"/, xml2)
    assert_match(/zoomScaleNormal="100"/, xml2)
  end

  test "sheet view selection round-trips via Xlsxrb.write and Xlsxrb.read" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "view_test.xlsx")
      Xlsxrb.write(path) do |w|
        w.sheet("Sheet1") do |s|
          s.freeze_pane(row: 1, column: 1)
          s.selection("B2", sqref: "B2:C3", pane: :bottom_right)
          s.sheet_view(top_left_cell: "A1", tab_selected: true, zoom_scale_normal: 120)
          s.row([1, 2, 3])
        end
        w.sheet("Sheet2") do |s|
          s.sheet_view(zoom_scale: 85)
          s.row([4, 5, 6])
        end
      end

      # Inspect raw XML
      Xlsxrb::Ooxml::ZipReader.open(path) do |z|
        xml1 = z.read_entry("xl/worksheets/sheet1.xml")
        assert_match(/tabSelected="1"/, xml1)
        assert_match(/zoomScaleNormal="120"/, xml1)
        assert_match(%r{<selection pane="bottomRight" activeCell="B2" sqref="B2:C3"/>}, xml1)

        xml2 = z.read_entry("xl/worksheets/sheet2.xml")
        assert_no_match(/tabSelected=/, xml2)
        assert_match(/zoomScale="85"/, xml2)
      end

      # Verify reader
      wb = Xlsxrb.load(path)
      s1 = wb.sheets[0]
      assert_equal({ active_cell: "B2", sqref: "B2:C3", pane: :bottom_right }, s1.selections.first.to_h)
      assert_true(s1.sheet_view.tab_selected?)
      assert_equal(120, s1.sheet_view.zoom_scale_normal)

      s2 = wb.sheets[1]
      assert_empty(s2.selections)
      assert_false(s2.sheet_view.tab_selected?)
      assert_equal(85, s2.sheet_view.zoom_scale)
    end
  end

  test "write_data_validations serializes showDropDown and imeMode" do
    buf = StringIO.new
    ws_writer = Xlsxrb::Ooxml::WorksheetWriter.new(buf)
    rules = [
      { sqref: "A1:A10", type: "custom", formula1: "LEN(A1)<=10", hide_drop_down: true, ime_mode: "hiragana" }
    ]
    ws_writer.send(:write_data_validations, rules)
    xml = buf.string
    assert_match(/showDropDown="1"/, xml)
    assert_match(/imeMode="hiragana"/, xml)

    Dir.mktmpdir do |dir|
      path = File.join(dir, "dv.xlsx")
      Xlsxrb.write(path) do |w|
        w.sheet("S") do |s|
          s.row(["Hello"])
          s.data_validation("A1:A10", type: :custom, formula1: "LEN(A1)<=10", hide_drop_down: true, ime_mode: :off)
        end
      end

      wb = Xlsxrb.load(path)
      dv = wb.sheet(0).data_validations.first
      assert_true(dv.hide_drop_down?)
      assert_equal(:off, dv.ime_mode)
    end
  end

  test "suppresses unstyled empty cell style attribute inheritance" do
    buf = StringIO.new
    ws_writer = Xlsxrb::Ooxml::WorksheetWriter.new(buf)
    ws_writer.start(columns: [{ index: 0, style_index: 3 }])

    # Row with style_index 10:
    # Cell A1: empty, no cell style -> should emit <c r="A1"/> without s="..."
    # Cell B1: empty, explicit cell style 5 -> should emit <c r="B1" s="5"/>
    # Cell C1: value "ok", no cell style -> should inherit row style 10: <c r="C1" s="10"...
    ws_writer.write_row(0, [
                          Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: nil),
                          Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: nil, style_index: 5),
                          Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 2, value: "ok")
                        ], attrs: { style_index: 10 })

    # Streaming row: nil cell without explicit style in styled row shouldn't emit <c s="...">
    ws_writer.write_row_values(1, ["val", nil], styles: [nil, nil], attrs: { style_index: 10 })
    ws_writer.finish

    xml = buf.string
    assert_match(%r{<c r="A1"/>}, xml)
    refute_match(/<c r="A1" s="/, xml)
    assert_match(%r{<c r="B1" s="5"/>}, xml)
    assert_match(/<c r="C1" s="10"/, xml)
    refute_match(/<c r="B2"/, xml)
  end

  test "preserves column min max ranges on roundtrip" do
    xml = <<~XML
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cols>
          <col min="1" max="10" width="15.5" customWidth="1" style="2"/>
        </cols>
        <sheetData>
          <row r="1">
            <c r="A1"><v>100</v></c>
            <c r="J1"><v>200</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    raw_cols = Xlsxrb::Ooxml::WorksheetParser.parse_columns(xml)
    assert_equal(1, raw_cols.first[:min])
    assert_equal(10, raw_cols.first[:max])
    assert_equal(2, raw_cols.first[:style_index])

    sheet = Xlsxrb.send(:build_worksheet, "Sheet1", xml, [], nil)
    col = sheet.columns.first
    assert_equal(0, col.index)
    assert_equal(9, col.end_index)
    assert_equal({}, col.unmapped_data)

    out = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(out)
    writer.start(columns: sheet.columns)
    writer.write_row(0, [0, 9].map { |index| Xlsxrb::Elements::Cell.new(row_index: 0, column_index: index, value: 100) })
    writer.write_row(1, sheet.rows.first.with(index: 1).cells)
    writer.finish

    res = out.string
    assert_match(%r{<col min="1" max="10" width="15\.5" customWidth="1" style="2"/>}, res)
    # Column style 2 goes to both A1 and J1 (0 and 9), and not to the cells that the file has without a style.
    assert_match(%r{<c r="A1" s="2"><v>100</v></c>}, res)
    assert_match(%r{<c r="J1" s="2"><v>100</v></c>}, res)
    assert_match(%r{<c r="A2"><v>100</v></c><c r="J2"><v>200</v></c>}, res)
  end

  test "StreamWriter supports state: :hidden, :very_hidden, and hidden: true" do
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      w.sheet("Visible") { |s| s.row(["a"]) }
      w.sheet("Hidden1", state: :hidden) { |s| s.row(["h1"]) }
      w.sheet("Hidden2", hidden: true) { |s| s.row(["h2"]) }
      w.sheet("VeryHidden", state: :very_hidden) { |s| s.row(["vh"]) }
      w.sheet("ViaStateMethod") do |s|
        s.state = :hidden
        s.row(["m"])
      end
    end

    reread = Xlsxrb.load(StringIO.new(buf.string))
    assert_equal([
                   ["Visible", :visible],
                   ["Hidden1", :hidden],
                   ["Hidden2", :hidden],
                   ["VeryHidden", :very_hidden],
                   ["ViaStateMethod", :hidden]
                 ], reread.sheets.map { |s| [s.name, s.state] })

    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_properties(state: :hidden) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_properties(hidden: true) } } }
    assert_raise(ArgumentError) { Xlsxrb.build { |w| w.sheet("S") { |s| s.sheet_properties = { state: :very_hidden } } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.sheet_properties(hidden: true) } } }
    assert_raise(ArgumentError) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.sheet_properties = { state: :very_hidden } } } }
  end

  test "StreamWriter and WorkbookBuilder reject invalid sheet state" do
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("Invalid", state: :foo) { |s| s.row([1]) }
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("Invalid") do |s|
          s.state = :invalid_state
        end
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("Invalid") do |s|
          s.state = :invalid_state
        end
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("Invalid", state: :bar) { |s| s.row([1]) }
      end
    end
  end

  test "enforces at least one visible sheet in strict_excel_mode" do
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("HiddenOnly", state: :hidden) { |s| s.row([1]) }
      end
    end

    assert_raise(ArgumentError) do
      Xlsxrb.build do |w|
        w.sheet("HiddenOnly", state: :hidden) { |s| s.row([1]) }
      end
    end

    # Allowed when strict_excel_mode is false
    non_strict_buf = StringIO.new
    assert_nothing_raised do
      Xlsxrb.write(non_strict_buf, strict_excel_mode: false) do |w|
        w.sheet("HiddenOnly", state: :hidden) { |s| s.row([1]) }
      end
    end
    assert_equal(:hidden, Xlsxrb.load(StringIO.new(non_strict_buf.string)).sheets.first.state)
  end

  test "WorksheetBuilder and StreamWriter support tab_color with rgb, theme, indexed, and auto" do
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      w.sheet("RGB1", tab_color: "#FF1122") { |s| s.row([1]) }
      w.sheet("RGB2") do |s|
        s.tab_color = "00AAFF"
        s.row([2])
      end
      w.sheet("Theme") do |s|
        s.tab_color = { theme: 5, tint: 0.4 }
        s.row([3])
      end
      w.sheet("Indexed") do |s|
        s.tab_color = { indexed: 12 }
        s.row([4])
      end
      w.sheet("Auto") do |s|
        s.tab_color = { auto: true }
        s.row([5])
      end
    end

    reread = Xlsxrb.load(StringIO.new(buf.string))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF1122"), reread.sheets[0].tab_color)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00AAFF"), reread.sheets[1].tab_color)
    assert_equal(5, reread.sheets[2].tab_color.theme)
    assert_in_delta(0.4, reread.sheets[2].tab_color.tint, 0.001)
    assert_equal(Xlsxrb::Elements::Color.new(indexed: 12), reread.sheets[3].tab_color)
    assert_equal(Xlsxrb::Elements::Color.new(auto: true), reread.sheets[4].tab_color)

    # Test via streaming reader (StreamSheet)
    streaming_colors = []
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      streaming_colors << [s.name, s.tab_color]
    end
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF1122"), streaming_colors[0][1])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00AAFF"), streaming_colors[1][1])
    assert_equal(5, streaming_colors[2][1].theme)
    assert_in_delta(0.4, streaming_colors[2][1].tint, 0.001)
    assert_equal(Xlsxrb::Elements::Color.new(indexed: 12), streaming_colors[3][1])
    assert_equal(Xlsxrb::Elements::Color.new(auto: true), streaming_colors[4][1])

    # Also test WorkbookBuilder (in-memory DOM write)
    wb = Xlsxrb.build do |b|
      b.sheet("RGB_DOM") do |s|
        s.tab_color = "FFAABB"
        s.row([10])
      end
      b.sheet("Theme_DOM") do |s|
        s.tab_color = { theme: 2, tint: -0.3 }
        s.row([20])
      end
    end
    dom_xlsx = Xlsxrb.write(wb)
    reread_dom = Xlsxrb.load(StringIO.new(dom_xlsx))
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFFAABB"), reread_dom.sheets[0].tab_color)
    assert_equal(2, reread_dom.sheets[1].tab_color.theme)
    assert_in_delta(-0.3, reread_dom.sheets[1].tab_color.tint, 0.001)
  end

  test "WorksheetBuilder and StreamWriter support ignored_errors authoring and round-trip" do
    wb = Xlsxrb.build do |b|
      b.sheet("DOMSheet") do |s|
        s.row(["0123", 456])
        s.ignored_error("A1:A10", number_stored_as_text: true)
        s.ignored_error("B1:B10", evaluation_error: true, formula_range: true)
        assert_equal 2, s.ignored_errors.size
        assert_instance_of Xlsxrb::Elements::IgnoredError, s.ignored_errors[0]
        assert s.ignored_errors.frozen?
      end
    end
    assert_equal 2, wb.sheet("DOMSheet").ignored_errors.size
    assert_equal "A1:A10", wb.sheet("DOMSheet").ignored_errors[0].sqref
    assert_true wb.sheet("DOMSheet").ignored_errors[0].number_stored_as_text?

    dom_xlsx = Xlsxrb.write(wb)
    reread_dom = Xlsxrb.load(StringIO.new(dom_xlsx))
    assert_equal 2, reread_dom.sheet(0).ignored_errors.size
    assert_equal "A1:A10", reread_dom.sheet(0).ignored_errors[0].sqref
    assert_true reread_dom.sheet(0).ignored_errors[0].number_stored_as_text?
    assert_equal "B1:B10", reread_dom.sheet(0).ignored_errors[1].sqref
    assert_true reread_dom.sheet(0).ignored_errors[1].evaluation_error?
    assert_true reread_dom.sheet(0).ignored_errors[1].formula_range?

    # Test via streaming writer
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      w.sheet("StreamSheet") do |s|
        s.row(["999", 888])
        s.ignored_error("A1:C5", two_digit_text_year: true, unlocked_formula: true)
        assert_equal 1, s.ignored_errors.size
        assert_instance_of Xlsxrb::Elements::IgnoredError, s.ignored_errors[0]
        assert s.ignored_errors.frozen?
      end
    end

    # Test via streaming reader
    stream_read_errors = []
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      stream_read_errors << s.ignored_errors
    end
    assert_equal 1, stream_read_errors.size
    assert_equal 1, stream_read_errors[0].size
    assert_equal "A1:C5", stream_read_errors[0][0].sqref
    assert_true stream_read_errors[0][0].two_digit_text_year?
    assert_true stream_read_errors[0][0].unlocked_formula?

    # Check XML contains <ignoredErrors>
    sheet_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_includes sheet_xml, '<ignoredErrors><ignoredError sqref="A1:C5" twoDigitTextYear="1" unlockedFormula="1"/></ignoredErrors>'
  end

  test "WorksheetBuilder and StreamWriter support phonetic_properties authoring and round-trip" do
    wb = Xlsxrb.build do |b|
      b.sheet("PhoneticDOM") do |s|
        s.row(%w[漢字 かんじ])
        s.phonetic_properties = { font_id: 1, type: :hiragana, alignment: :distributed }
      end
    end

    props = wb.sheet("PhoneticDOM").phonetic_properties
    assert_equal 1, props.font_id
    assert_equal :hiragana, props.type
    assert_equal :distributed, props.alignment

    dom_xlsx = Xlsxrb.write(wb)
    reread_dom = Xlsxrb.load(StringIO.new(dom_xlsx))
    dom_props = reread_dom.sheet(0).phonetic_properties
    assert_equal 1, dom_props.font_id
    assert_equal :hiragana, dom_props.type
    assert_equal :distributed, dom_props.alignment

    # Test via streaming writer
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      w.sheet("PhoneticStream") do |s|
        s.row(%w[東京 とうきょう])
        s.phonetic_properties = { font_id: 2, type: :fullwidth_katakana, alignment: :left }
      end
    end

    # Test via streaming reader
    stream_props = nil
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      stream_props = s.phonetic_properties
    end
    assert_equal 2, stream_props.font_id
    assert_equal :fullwidth_katakana, stream_props.type
    assert_equal :left, stream_props.alignment

    # Check XML contains <phoneticPr>
    sheet_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_includes sheet_xml, '<phoneticPr fontId="2" type="fullwidthKatakana" alignment="left"/>'
  end

  test "WorksheetBuilder and StreamWriter support code_name, fit_to_page, and sheet_calc_pr authoring and round-trip" do
    wb = Xlsxrb.build do |b|
      b.code_name = "WorkbookCode"
      b.sheet("SheetDOM", code_name: "SheetCode") do |s|
        s.row([1, 2, 3])
        s.fit_to_page = true
        s.page_setup(fit_to_width: 1, fit_to_height: 2)
        s.sheet_calculation_properties = { full_calculation_on_load: true }
      end
    end

    assert_equal "WorkbookCode", wb.code_name
    ws = wb.sheet(0)
    assert_equal "SheetCode", ws.code_name
    assert_equal true, ws.fit_to_page?
    assert_equal true, ws.full_calculation_on_load?
    assert_equal({ full_calculation_on_load: true }, ws.sheet_calculation_properties.to_h)

    dom_xlsx = Xlsxrb.write(wb)
    reread = Xlsxrb.load(StringIO.new(dom_xlsx))
    assert_equal "WorkbookCode", reread.code_name
    r_ws = reread.sheet(0)
    assert_equal "SheetCode", r_ws.code_name
    assert_equal true, r_ws.fit_to_page?
    assert_equal true, r_ws.full_calculation_on_load?
    assert_equal({ full_calculation_on_load: true }, r_ws.sheet_calculation_properties.to_h)
    refute(r_ws.sheet_properties.to_h.key?(:full_calculation_on_load))

    # Verify explicit full_calculation_on_load: false round-trips on SheetCalculationProperties
    wb_false = Xlsxrb.build do |b|
      b.sheet("SFalse") { |s| s.sheet_calculation_properties(full_calculation_on_load: false) }
    end
    reread_false = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb_false)))
    assert_false(reread_false.sheet(0).full_calculation_on_load?)
    assert_equal({ full_calculation_on_load: false }, reread_false.sheet(0).sheet_calculation_properties.to_h)
    Xlsxrb.read(StringIO.new(Xlsxrb.write(wb_false))) do |ss|
      assert_false(ss.full_calculation_on_load?)
      assert_equal({ full_calculation_on_load: false }, ss.sheet_calculation_properties.to_h)
      refute(ss.sheet_properties.to_h.key?(:full_calculation_on_load))
    end

    # Test streaming writer & streaming reader
    buf = StringIO.new
    Xlsxrb.write(buf) do |w|
      w.code_name = "StreamWorkbook"
      w.sheet("StreamSheet") do |s|
        s.code_name = "StreamSheetCode"
        s.page_setup(fit_to_width: 2, fit_to_height: 3)
        s.sheet_calculation_properties = { full_calculation_on_load: true }
        s.row([10, 20])
      end
    end

    stream_read_code = nil
    stream_read_ftp = nil
    stream_read_fcol = nil
    stream_read_calc = nil
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      stream_read_code = s.code_name
      stream_read_ftp = s.fit_to_page?
      stream_read_fcol = s.full_calculation_on_load?
      stream_read_calc = s.sheet_calculation_properties.to_h
    end
    assert_equal "StreamSheetCode", stream_read_code
    assert_equal true, stream_read_ftp
    assert_equal true, stream_read_fcol
    assert_equal({ full_calculation_on_load: true }, stream_read_calc)

    # Check XML output
    wb_xml = read_xml_from_xlsx(buf.string, "xl/workbook.xml")
    assert_includes wb_xml, 'codeName="StreamWorkbook"'

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_includes ws_xml, 'codeName="StreamSheetCode"'
    assert_includes ws_xml, '<pageSetUpPr fitToPage="1"/>'
    assert_includes ws_xml, '<sheetCalcPr fullCalcOnLoad="1"/>'
  end

  test "supports worksheet background image in WorksheetBuilder and Elements::Worksheet round-trip" do
    dummy_png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
      0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41,
      0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
      0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00,
      0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
      0x42, 0x60, 0x82
    ].pack("C*")

    wb = Xlsxrb.build do |w|
      w.sheet("BgSheet") do |s|
        s.row(%w[Hello World])
        s.background_image = { data: dummy_png, extension: "png" }
      end
    end

    sheet = wb.sheets.first
    assert_not_nil sheet.background_image
    assert_equal "png", sheet.background_image.extension
    assert_equal dummy_png.b, sheet.background_image.data

    # Write out and re-read
    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf, wb)

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{<picture r:id="rId\d+"/>}, ws_xml)

    rels_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/_rels/sheet1.xml.rels")
    assert_includes rels_xml, 'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"'
    assert_includes rels_xml, 'Target="../media/sheet1_bg.png"'

    ct_xml = read_xml_from_xlsx(buf.string, "[Content_Types].xml")
    assert_includes ct_xml, '<Default Extension="png" ContentType="image/png"/>'

    # DOM Read
    read_wb = Xlsxrb.load(StringIO.new(buf.string))
    read_sheet = read_wb.sheets.first
    assert_not_nil read_sheet.background_image
    assert_equal dummy_png.b, read_sheet.background_image.data
    assert_equal "png", read_sheet.background_image.extension
    assert_equal "image/png", read_sheet.background_image.content_type

    # Lossless round-trip write
    buf2 = StringIO.new
    buf2.binmode
    Xlsxrb.write(buf2, read_wb)
    ws_xml2 = read_xml_from_xlsx(buf2.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{<picture r:id="rId\d+"/>}, ws_xml2)
  end

  test "supports worksheet background image in StreamWriter, streaming read, and file data" do
    dummy_png = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
      0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41,
      0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
      0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00,
      0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
      0x42, 0x60, 0x82
    ].pack("C*")

    tmp_img = Tempfile.new(["bg_dummy", ".png"])
    tmp_img.binmode
    tmp_img.write(dummy_png)
    tmp_img.close

    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf) do |w|
      w.sheet("StreamBg") do |s|
        s.row(["Cell1"])
        s.background_image = File.binread(tmp_img.path)
      end
    end

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{<picture r:id="rId\d+"/>}, ws_xml)

    # Stream read
    bg_from_stream = nil
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      bg_from_stream = s.background_image
    end
    assert_not_nil bg_from_stream
    assert_equal dummy_png.b, bg_from_stream.data
    assert_equal "png", bg_from_stream.extension
  ensure
    tmp_img&.close!
  end

  test "WorksheetWriter#write_row_values safely writes strings as inlineStr without shared strings" do
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.start
    rt1 = Xlsxrb::Elements::RichText.new(runs: [Xlsxrb::Elements::RichTextRun.new(text: "rt_unstyled")])
    rt2 = Xlsxrb::Elements::RichText.new(runs: [Xlsxrb::Elements::RichTextRun.new(text: "rt_styled")])
    writer.write_row_values(0, ["hello", rt1, 123])
    writer.write_row_values(1, ["world", rt2], styles: [1, 2])
    writer.finish

    xml = io.string
    assert_match(%r{<c r="A1" t="inlineStr"><is><t>hello</t></is></c>}, xml)
    assert_match(%r{<c r="B1" t="inlineStr"><is><r><t>rt_unstyled</t></r></is></c>}, xml)
    assert_match(%r{<c r="C1"><v>123</v></c>}, xml)
    assert_match(%r{<c r="A2" s="1" t="inlineStr"><is><t>world</t></is></c>}, xml)
    assert_match(%r{<c r="B2" s="2" t="inlineStr"><is><r><t>rt_styled</t></r></is></c>}, xml)
  end

  test "StreamWriter supports hierarchical dxf Hash with boolean false and auto/theme colors" do
    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf) do |w|
      w.sheet("Sheet1") do |s|
        s.row([10, 20])
        # First rule with custom dxf
        s.conditional_format("A1:A10", type: :cell_is, operator: :greater_than, formulas: "15", priority: 1,
                                       font: { bold: false, italic: false, color: { auto: true } },
                                       fill: { pattern_type: :none, background_color: "FFFF00" })
        # Second rule with identical dxf (should reuse dxfId 0)
        s.conditional_format("B1:B10", type: :cell_is, operator: :less_than, formulas: "5", priority: 2,
                                       font: { bold: false, italic: false, color: { auto: true } },
                                       fill: { pattern_type: :none, background_color: "FFFF00" })
        # Third rule with theme/tint color in dxf
        s.conditional_format("C1:C10", type: :expression, formulas: "C1>0", priority: 3,
                                       font: { color: { theme: 1, tint: -0.25 } },
                                       fill: { pattern_type: :solid, foreground_color: "00FF00" })
      end
    end

    styles_xml = read_xml_from_xlsx(buf.string, "xl/styles.xml")
    assert_match(/<dxfs count="2">/, styles_xml)
    # DXF 0 font: bold=0, italic=0, color auto=1
    assert_match(%r{<b val="0"/>}, styles_xml)
    assert_match(%r{<i val="0"/>}, styles_xml)
    assert_match(%r{<color auto="1"/>}, styles_xml)
    # DXF 0 fill: patternType="none", bgColor FFFFFF00
    assert_match(%r{<patternFill patternType="none">\s*<bgColor rgb="FFFFFF00"/>\s*</patternFill>}, styles_xml)
    # DXF 1 font: color theme="1" tint="-0.25"
    assert_match(%r{<color theme="1" tint="-0.25"/>}, styles_xml)

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(/<cfRule type="cellIs" priority="1" operator="greaterThan" dxfId="0">/, ws_xml)
    assert_match(/<cfRule type="cellIs" priority="2" operator="lessThan" dxfId="0">/, ws_xml)
    assert_match(/<cfRule type="expression" priority="3" dxfId="1">/, ws_xml)

    wb = Xlsxrb.load(StringIO.new(buf.string))
    assert_equal(2, wb.styles.differential_formats.size)
    assert_false(wb.styles.differential_formats[0].font.bold?)
    assert_false(wb.styles.differential_formats[0].font.italic?)
    assert_equal(true, wb.styles.differential_formats[0].font.color.auto?)
    assert_equal(:none, wb.styles.differential_formats[0].fill.pattern_type)
    assert_equal("FFFFFF00", wb.styles.differential_formats[0].fill.background_color.rgb)
    assert_equal(1, wb.styles.differential_formats[1].font.color.theme)
    assert_equal(-0.25, wb.styles.differential_formats[1].font.color.tint)
  end

  test "Ooxml::Writer#add_conditional_format supports dxf option and deduplication" do
    writer = Xlsxrb::Ooxml::Writer.new
    dxf_spec = {
      font: { bold: false, strike: false, color: { auto: true } },
      fill: { pattern_type: :none, background_color: "FF0000" }
    }
    writer.add_conditional_format("A1:A10", type: :cell_is, operator: :equal, formulas: "0", **dxf_spec)
    writer.add_conditional_format("B1:B10", type: :cell_is, operator: :equal, formulas: "1", **dxf_spec)

    cfs = writer.conditional_formats
    assert_equal(2, cfs.size)
    assert_equal(0, cfs[0][:differential_format_id])
    assert_equal(0, cfs[1][:differential_format_id])
    assert_equal(1, writer.differential_formats.size)
  end

  test "StreamWriter#skip_rows advances row cursor without writing empty row tags" do
    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf) do |w|
      w.sheet("Sheet1") do |s|
        s.row(["Row 1"])
        s.skip_rows(1)
        s.row(["Row 3"])
        s.skip_rows(2)
        s.row(["Row 6"])
      end
    end

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(/<row r="1">/, ws_xml)
    refute_match(/<row r="2"/, ws_xml)
    assert_match(/<row r="3">/, ws_xml)
    refute_match(/<row r="4"/, ws_xml)
    refute_match(/<row r="5"/, ws_xml)
    assert_match(/<row r="6">/, ws_xml)

    rows = []
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      s.each { |r| rows << [r.index, r.values] }
    end
    assert_equal([[0, ["Row 1"]], [2, ["Row 3"]], [5, ["Row 6"]]], rows)

    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") { |s| s.skip_rows(0) }
      end
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new) do |w|
        w.sheet("S") { |s| s.skip_rows(-2) }
      end
    end
  end

  test "WorksheetBuilder#skip_rows advances row indices without writing empty row tags" do
    wb = Xlsxrb.build do |b|
      b.sheet("Sheet1") do |s|
        s.row(["Row 1"])
        s.skip_rows(1)
        s.row(["Row 3"])
        s.skip_rows(2)
        s.row(["Row 6"])
      end
    end

    sheet = wb.sheets.first
    assert_equal(3, sheet.rows.size)
    assert_equal(0, sheet.rows[0].index)
    assert_equal(2, sheet.rows[1].index)
    assert_equal(5, sheet.rows[2].index)

    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf, wb)

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(/<row r="1"/, ws_xml)
    refute_match(/<row r="2"/, ws_xml)
    assert_match(/<row r="3"/, ws_xml)
    refute_match(/<row r="4"/, ws_xml)
    refute_match(/<row r="5"/, ws_xml)
    assert_match(/<row r="6"/, ws_xml)

    assert_raise(ArgumentError) do
      Xlsxrb.build { |b| b.sheet("S") { |s| s.skip_rows(0) } }
    end
  end

  test "StreamWriter and WorksheetProxy support default_font configuration" do
    buf1 = StringIO.new
    buf1.binmode
    Xlsxrb.write(buf1, default_font: { name: "Noto Sans CJK JP", size: 10, family: 2 }) do |w|
      w.sheet("Sheet1") { |s| s.row(["Hello"]) }
    end

    styles_xml1 = read_xml_from_xlsx(buf1.string, "xl/styles.xml")
    assert_match(/<sz val="10"/, styles_xml1)
    assert_match(/<name val="Noto Sans CJK JP"/, styles_xml1)
    assert_match(/<family val="2"/, styles_xml1)

    wb1 = Xlsxrb.load(StringIO.new(buf1.string))
    assert_equal("Noto Sans CJK JP", wb1.styles.fonts[0].name)
    assert_equal(10.0, wb1.styles.fonts[0].size.to_f)

    # Calling default_font on StreamWriter
    buf2 = StringIO.new
    buf2.binmode
    Xlsxrb.write(buf2) do |w|
      w.default_font("Arial", 12, bold: true)
      w.sheet("Sheet1") { |s| s.row(["Hello"]) }
    end

    styles_xml2 = read_xml_from_xlsx(buf2.string, "xl/styles.xml")
    assert_match(%r{<b/>}, styles_xml2)
    assert_match(/<sz val="12"/, styles_xml2)
    assert_match(/<name val="Arial"/, styles_xml2)

    # Calling default_font on StreamWriter before sheet
    buf3 = StringIO.new
    buf3.binmode
    Xlsxrb.write(buf3) do |w|
      w.default_font(name: "Yu Gothic", size: 11)
      w.sheet("Sheet1") do |s|
        s.row(["Hello"])
      end
    end

    styles_xml3 = read_xml_from_xlsx(buf3.string, "xl/styles.xml")
    assert_match(/<sz val="11"/, styles_xml3)
    assert_match(/<name val="Yu Gothic"/, styles_xml3)
  end

  test "WorkbookBuilder supports default_font configuration" do
    wb1 = Xlsxrb.build(default_font: { name: "Noto Sans CJK JP", size: 10, family: 2 }) do |b|
      b.sheet("Sheet1") { |s| s.row(["Hello"]) }
    end

    buf1 = StringIO.new
    buf1.binmode
    Xlsxrb.write(buf1, wb1)

    styles_xml1 = read_xml_from_xlsx(buf1.string, "xl/styles.xml")
    assert_match(/<sz val="10"/, styles_xml1)
    assert_match(/<name val="Noto Sans CJK JP"/, styles_xml1)
    assert_match(/<family val="2"/, styles_xml1)

    wb_read = Xlsxrb.load(StringIO.new(buf1.string))
    assert_equal("Noto Sans CJK JP", wb_read.styles.fonts[0].name)
    assert_equal(10.0, wb_read.styles.fonts[0].size.to_f)

    wb2 = Xlsxrb.build do |b|
      b.default_font("Arial", 12)
      b.sheet("Sheet1") { |s| s.row(["Hello"]) }
    end

    buf2 = StringIO.new
    buf2.binmode
    Xlsxrb.write(buf2, wb2)

    styles_xml2 = read_xml_from_xlsx(buf2.string, "xl/styles.xml")
    assert_match(/<sz val="12"/, styles_xml2)
    assert_match(/<name val="Arial"/, styles_xml2)
  end

  test "StreamWriter with shared_strings: false writes inline strings and omits sharedStrings.xml" do
    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf, shared_strings: false) do |w|
      assert_equal(false, w.shared_strings?)
      w.sheet("Data") do |s|
        s.style(:header, bold: true)
        s.row(%w[Item Count Price], cell_styles: [:header, nil, nil])
        s.row(["Widget", 42, 19.99])
        s.row(["Gadget", 100, 5.50])
      end
    end

    assert_nil(read_xml_from_xlsx(buf.string, "xl/sharedStrings.xml"))

    rels_xml = read_xml_from_xlsx(buf.string, "xl/_rels/workbook.xml.rels")
    refute_match(/sharedStrings/, rels_xml)

    ct_xml = read_xml_from_xlsx(buf.string, "[Content_Types].xml")
    refute_match(/sharedStrings/, ct_xml)

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{t="inlineStr"><is><t>Item</t></is></c>}, ws_xml)
    assert_match(%r{t="inlineStr"><is><t>Widget</t></is></c>}, ws_xml)
    refute_match(/t="s"/, ws_xml)

    # Read back with in-memory reader
    wb = Xlsxrb.load(StringIO.new(buf.string))
    sheet = wb.sheets.first
    assert_equal([
                   %w[Item Count Price],
                   ["Widget", 42, 19.99],
                   ["Gadget", 100, 5.50]
                 ], sheet.rows.map { |r| r.cells.map(&:value) })

    # Read back with streaming reader
    stream_rows = []
    Xlsxrb.read(StringIO.new(buf.string)) do |s|
      s.each { |r| stream_rows << r.values }
    end
    assert_equal([
                   %w[Item Count Price],
                   ["Widget", 42, 19.99],
                   ["Gadget", 100, 5.50]
                 ], stream_rows)
  end

  test "Xlsxrb.write in-memory with shared_strings: false writes inline strings and omits sharedStrings.xml" do
    wb = Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        s.row(%w[Hello World])
        s.row([123, true])
      end
    end

    buf = StringIO.new
    buf.binmode
    Xlsxrb.write(buf, wb, shared_strings: false)

    assert_nil(read_xml_from_xlsx(buf.string, "xl/sharedStrings.xml"))

    rels_xml = read_xml_from_xlsx(buf.string, "xl/_rels/workbook.xml.rels")
    refute_match(/sharedStrings/, rels_xml)

    ct_xml = read_xml_from_xlsx(buf.string, "[Content_Types].xml")
    refute_match(/sharedStrings/, ct_xml)

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{t="inlineStr"><is><t>Hello</t></is></c>}, ws_xml)
    assert_match(%r{t="inlineStr"><is><t>World</t></is></c>}, ws_xml)
    refute_match(/t="s"/, ws_xml)

    read_wb = Xlsxrb.load(StringIO.new(buf.string))
    read_sheet = read_wb.sheets.first
    assert_equal([%w[Hello World], [123, true]], read_sheet.rows.map { |r| r.cells.map(&:value) })
  end

  test "StreamWriter supports configurable compression_level" do
    sample_data = Array.new(200) { |i| ["Product #{i}", i * 10, i * 1.5, "Category #{i % 5}"] }

    buf_fast = StringIO.new
    buf_fast.binmode
    Xlsxrb.write(buf_fast, compression_level: 1) do |w|
      assert_equal(1, w.compression_level)
      w.sheet("Sheet1") do |s|
        sample_data.each { |row| s.row(row) }
      end
    end

    buf_best = StringIO.new
    buf_best.binmode
    Xlsxrb.write(buf_best, compression_level: 9) do |w|
      assert_equal(9, w.compression_level)
      w.sheet("Sheet1") do |s|
        sample_data.each { |row| s.row(row) }
      end
    end

    # Level 1 should be larger than level 9 on repetitive data
    assert_operator buf_fast.string.bytesize, :>, buf_best.string.bytesize

    # Verify both archives read back identically
    rows_fast = []
    Xlsxrb.read(StringIO.new(buf_fast.string)) do |s|
      s.each { |r| rows_fast << r.values }
    end
    assert_equal(sample_data, rows_fast)

    rows_best = []
    Xlsxrb.read(StringIO.new(buf_best.string)) do |s|
      s.each { |r| rows_best << r.values }
    end
    assert_equal(sample_data, rows_best)

    # Test level 4
    buf_lvl4 = StringIO.new
    buf_lvl4.binmode
    Xlsxrb.write(buf_lvl4, compression_level: 4) do |w|
      assert_equal(4, w.compression_level)
      w.sheet("Sheet1") { |s| s.row(["Test", 123]) }
    end
    wb_read = Xlsxrb.load(StringIO.new(buf_lvl4.string))
    assert_equal([["Test", 123]], wb_read.sheets.first.rows.map { |r| r.cells.map(&:value) })

    # Invalid compression levels raise ArgumentError
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new, compression_level: 10) { |w| w.sheet("S") { |s| s.row([1]) } }
    end
    assert_raise(ArgumentError) do
      Xlsxrb.write(StringIO.new, compression_level: -5) { |w| w.sheet("S") { |s| s.row([1]) } }
    end
  end

  test "Date and Time cells keep their number format when styled without one" do
    date = Date.new(2026, 1, 2)
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    # An explicit number format still wins: the date reads back as its serial number.
    expected = [[[date, "yyyy-mm-dd"], [time, "yyyy-mm-dd hh:mm:ss"], ["text", "General"]], [[46_025, "#,##0"]]]
    read_back = lambda do |data|
      wb = Xlsxrb.load(StringIO.new(data))
      rows = wb.sheets.first.rows
      first = rows.first.cells.first
      assert_true(wb.styles.font(wb.styles.cell_format(first.style_index).font_id).bold?, "bold survives on the date cell")
      rows.map do |r|
        r.cells.map do |c|
          shown = if !c.date_format? then c.value
                  elsif c.number_format.include?("h") then c.to_time
                  else c.to_date
                  end
          [shown, c.number_format]
        end
      end
    end

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:hl, bold: true)
      w.style(:money, number_format: "#,##0")
      w.sheet("S") do |s|
        s.row([date, time, "text"], cell_styles: :hl)
        s.row([Date.new(2026, 1, 3)], cell_styles: [:money])
      end
    end
    assert_equal(expected, read_back.call(io.string))

    built = Xlsxrb.build do |b|
      b.style(:hl, bold: true)
      b.style(:money, number_format: "#,##0")
      b.sheet("S") do |s|
        s.row([date, time, "text"], cell_styles: %i[hl hl hl])
        s.row([Date.new(2026, 1, 3)], cell_styles: [:money])
      end
    end
    assert_equal(expected, read_back.call(Xlsxrb.write(built)))
  end

  test "DateTime cell values and serials keep their time of day" do
    dt = DateTime.new(2026, 1, 2, 12, 0, 0)
    assert_equal(46_024.5, Xlsxrb.time_to_serial(dt))
    assert_raise(ArgumentError) { Xlsxrb.date_to_serial(dt) } unless defined?(RBS::Test)

    expected = [[[46_024.5, "yyyy-mm-dd hh:mm:ss"], [46_024, "yyyy-mm-dd"]], [[46_024.5, "yyyy-mm-dd hh:mm:ss"]]]
    read_back = ->(data) { Xlsxrb.load(StringIO.new(data)).sheets.first.rows.map { |r| r.cells.map { |c| [c.value, c.number_format] } } }

    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:b, bold: true)
      w.sheet("S") do |s|
        s.row([dt, Date.new(2026, 1, 2)])
        s.row([dt], cell_styles: [:b])
      end
    end
    assert_equal(expected, read_back.call(io.string))

    built = Xlsxrb.build do |b|
      b.style(:b, bold: true)
      b.sheet("S") do |s|
        s.row([dt, Date.new(2026, 1, 2)])
        s.row([dt], cell_styles: [:b])
      end
    end
    assert_equal(expected, read_back.call(Xlsxrb.write(built)))
  end

  test "StyleBuilder#with_number_format copies the style without changing it" do
    original = Xlsxrb::StyleBuilder.new("hl")
    original.__send__(:apply_options_internal!, bold: true, fill_color: "FFFF00")
    copy = original.with_number_format("hl_date", "yyyy-mm-dd")

    assert_equal(["hl_date", "yyyy-mm-dd", true], [copy.name, copy.number_format, copy.bold?])
    assert_equal(["hl", nil], [original.name, original.number_format])
    copy.italic = true
    assert_false(original.italic?)
  end

  test "omitted or nil compression_level writes with DEFAULT_COMPRESSION_LEVEL" do
    rows = Array.new(300) { |i| ["Product #{i}", i * 10, i * 1.5] }
    stream = lambda do |**opts|
      io = StringIO.new
      level = nil
      Xlsxrb.write(io, **opts) do |w|
        level = w.compression_level
        w.sheet("Sheet1") { |s| rows.each { |row| s.row(row) } }
      end
      [io.string, level]
    end
    explicit, = stream.call(compression_level: Xlsxrb::DEFAULT_COMPRESSION_LEVEL)
    assert_equal([explicit, Xlsxrb::DEFAULT_COMPRESSION_LEVEL], stream.call)
    assert_equal([explicit, Xlsxrb::DEFAULT_COMPRESSION_LEVEL], stream.call(compression_level: nil))
    assert_not_equal(explicit, stream.call(compression_level: 9).first)

    wb = Xlsxrb.build { |b| b.sheet("Sheet1") { |s| rows.each { |row| s.row(row) } } }
    assert_equal(Xlsxrb.write(wb, compression_level: Xlsxrb::DEFAULT_COMPRESSION_LEVEL), Xlsxrb.write(wb))
    assert_equal(Xlsxrb.write(wb, compression_level: Xlsxrb::DEFAULT_COMPRESSION_LEVEL), Xlsxrb.write(wb))
  end

  test "Xlsxrb.write in-memory supports configurable compression_level" do
    wb = Xlsxrb.build do |b|
      b.sheet("Sheet1") do |s|
        100.times { |i| s.row(["Row #{i}", i]) }
      end
    end

    buf_lvl1 = StringIO.new
    buf_lvl1.binmode
    Xlsxrb.write(buf_lvl1, wb, compression_level: 1)

    buf_lvl9 = StringIO.new
    buf_lvl9.binmode
    Xlsxrb.write(buf_lvl9, wb, compression_level: 9)

    assert_operator buf_lvl1.string.bytesize, :>, buf_lvl9.string.bytesize

    read_wb = Xlsxrb.load(StringIO.new(buf_lvl1.string))
    assert_equal(100, read_wb.sheets.first.rows.size)
  end

  test "StreamWriter with shared_strings: false preserves formatted runs in RichText across unstyled and styled rows" do
    buf = StringIO.new
    buf.binmode
    rt_unstyled = Xlsxrb.rich_text(
      { text: "Bold", font: { bold: true, color: "FFFF0000" } },
      { text: " Normal" }
    )
    rt_styled = Xlsxrb.rich_text(
      { text: "Italic", font: { italic: true } },
      { text: " Blue", font: { color: { rgb: "FF0000FF" } } }
    )
    Xlsxrb.write(buf, shared_strings: false) do |w|
      w.sheet("RichTextSheet") do |s|
        s.style(:header, fill_color: "FFEEEEEE")
        s.row([rt_unstyled, "Plain"])
        s.row([rt_styled, "PlainStyled"], cell_styles: [:header, nil])
      end
    end

    ws_xml = read_xml_from_xlsx(buf.string, "xl/worksheets/sheet1.xml")
    assert_match(%r{<c r="A1" t="inlineStr"><is><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>Bold</t></r><r><t xml:space="preserve"> Normal</t></r></is></c>}, ws_xml)
    assert_match(%r{<c r="A2" s="[0-9]+" t="inlineStr"><is><r><rPr><i/></rPr><t>Italic</t></r><r><rPr><color rgb="FF0000FF"/></rPr><t xml:space="preserve"> Blue</t></r></is></c>}, ws_xml)
    refute_match(%r{<is><t>Bold Normal</t></is>}, ws_xml)
    refute_match(%r{<is><t>Italic Blue</t></is>}, ws_xml)

    # Read back with Ooxml::Reader
    reader = Xlsxrb::Ooxml::Reader.new(buf.string)
    read_rt1 = reader.cells["A1"]
    assert_instance_of(Xlsxrb::Elements::RichText, read_rt1)
    assert_equal(2, read_rt1.runs.size)
    assert_equal("Bold", read_rt1.runs[0].text)
    assert_true(read_rt1.runs[0].font.bold?)
    assert_equal(" Normal", read_rt1.runs[1].text)

    read_rt2 = reader.cells["A2"]
    assert_instance_of(Xlsxrb::Elements::RichText, read_rt2)
    assert_equal(2, read_rt2.runs.size)
    assert_equal("Italic", read_rt2.runs[0].text)
    assert_true(read_rt2.runs[0].font.italic?)

    # Read back with streaming reader returns concatenated text
    wb = Xlsxrb.load(StringIO.new(buf.string))
    sheet = wb.sheet(0)
    assert_equal("Bold Normal", sheet["A1"].value.to_s)
    assert_equal("Italic Blue", sheet["A2"].value.to_s)
  end

  test "data_validation with coordinates, list: array, and multiline prompt/error in in-memory build" do
    doc = Xlsxrb.build do |w|
      w.sheet("Data") do |s|
        s.row(["Header 1", "Header 2"])
        s.row(["Val 1", "Val 2"])
        s.data_validation(columns: 0, rows: 1..9, except_rows: [4, 5],
                          list: %w[Active Inactive],
                          allow_blank: true,
                          prompt: "Choose status:\nActive or Inactive",
                          error: "Invalid selection!\r\nPlease select from dropdown.")
      end
    end

    data = Xlsxrb.write(doc)
    sheet_xml = read_xml_from_xlsx(data, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, 'sqref="A2:A4 A7:A10"')
    assert_include(sheet_xml, 'type="list"')
    assert_include(sheet_xml, 'allowBlank="1"')
    assert_include(sheet_xml, 'showInputMessage="1"')
    assert_include(sheet_xml, 'showErrorMessage="1"')
    assert_include(sheet_xml, 'prompt="Choose status:_x000a_Active or Inactive"')
    assert_include(sheet_xml, 'error="Invalid selection!_x000a_Please select from dropdown."')
    assert_include(sheet_xml, "<formula1>&quot;Active,Inactive&quot;</formula1>")
  end

  test "data_validation with coordinates in streaming mode" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("StreamData") do |s|
        s.row(["Header"])
        s.row(["Data"])
        s.data_validation(columns: 0, rows: 1, list: %w[Yes No])
      end
    end

    sheet_xml = read_xml_from_xlsx(io.string.b, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<dataValidation sqref="A2" type="list" showErrorMessage="1">')
    assert_include(sheet_xml, "<formula1>&quot;Yes,No&quot;</formula1>")
  end

  test "data_validation block syntax supports columns, rows, except_rows, and list=" do
    doc = Xlsxrb.build do |w|
      w.sheet("BlockData") do |s|
        s.data_validation do |dv|
          dv.columns = 1
          dv.rows = 1..4
          dv.except_rows = 2
          dv.list = %w[High Medium Low]
          dv.prompt = "Select priority"
        end
      end
    end

    data = Xlsxrb.write(doc)
    sheet_xml = read_xml_from_xlsx(data, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<dataValidation sqref="B2 B4:B5" type="list"')
    assert_include(sheet_xml, 'showInputMessage="1"')
    assert_include(sheet_xml, 'prompt="Select priority"')
    assert_include(sheet_xml, "<formula1>&quot;High,Medium,Low&quot;</formula1>")
  end

  test "multiple sheet.column calls merge attributes and maintain column sorting in in-memory mode" do
    doc = Xlsxrb.build do |w|
      w.sheet("Cols") do |s|
        s.style(:heading, bold: true)
        s.column(2, width: 30.0)
        s.column(0, width: 10.0)
        s.column(0, column_style: :heading, hidden: true)
        s.column(1, width: 20.0)
        s.row(%w[A B C])
      end
    end

    sheet = doc.sheet("Cols")
    cols = sheet.columns
    assert_equal([0, 1, 2], cols.map(&:index))
    assert_equal(10.0, cols[0].width)
    assert_true(doc.styles.font(doc.styles.cell_format(cols[0].style_index).font_id).bold?)
    assert_equal(true, cols[0].hidden?)
    assert_equal(20.0, cols[1].width)
    assert_equal(30.0, cols[2].width)
  end

  test "multiple sheet.column calls merge attributes and maintain column sorting in streaming mode" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:header, bold: true)
      w.sheet("StreamCols") do |s|
        s.column(1, width: 25.0)
        s.column(0, width: 15.0)
        s.column(0, column_style: :header)
        s.row(["Col 0", "Col 1"])
      end
    end

    sheet_xml = read_xml_from_xlsx(io.string.b, "xl/worksheets/sheet1.xml")
    assert_match(%r{<col min="1" max="1" width="15\.0" customWidth="1" style="\d+"/>}, sheet_xml)
    assert_include(sheet_xml, '<col min="2" max="2" width="25.0" customWidth="1"/>')
    assert_operator(sheet_xml.index('min="1"'), :<, sheet_xml.index('min="2"'))
  end

  test "column with style inherits default_column_width from sheet_format" do
    doc = Xlsxrb.build do |w|
      w.sheet("FormatCols") do |s|
        s.style(:highlight, fill_color: "FFFF00")
        s.sheet_format(default_column_width: 18.5)
        s.column(0, column_style: :highlight)
        s.row(["Styled Column"])
      end
    end

    data = Xlsxrb.write(doc)
    sheet_xml = read_xml_from_xlsx(data, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<col min="1" max="1" width="18.5" customWidth="1"')
  end

  test "streamed column with style inherits default_column_width from sheet_format" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:highlight, fill_color: "FFFF00")
      w.sheet("FormatCols") do |s|
        s.sheet_format(default_column_width: 18.5)
        s.column(0, column_style: :highlight)
        s.row(["Styled Column"])
      end
    end

    sheet_xml = read_xml_from_xlsx(io.string.b, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<col min="1" max="1" width="18.5" customWidth="1"')
  end

  test "cell style :default or :none produces s=\"0\" overriding column style" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.style(:col_style, bold: true)
      w.sheet("Override") do |s|
        s.column(0, column_style: :col_style)
        s.row(["Overridden"], cell_styles: [:default])
        s.row(["Inherited"])
      end
    end

    sheet_xml = read_xml_from_xlsx(io.string.b, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<c r="A1" s="0"')
    assert_include(sheet_xml, '<c r="A2" s="1"')
  end

  test "Xlsxrb.rich_text merges base_font into runs" do
    base = { name: "Noto Sans", size: 11, color: "FF000000" }
    rt = Xlsxrb.rich_text("Normal ", ["Bold ", { bold: true }], ["Red", { color: "FFFF0000" }], base_font: base)
    runs = rt.runs
    assert_equal(3, runs.size)

    assert_equal("Noto Sans", runs[0].font.name)
    assert_equal(11, runs[0].font.size)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF000000"), runs[0].font.color)

    assert_true(runs[1].font.bold?)
    assert_equal("Noto Sans", runs[1].font.name)

    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), runs[2].font.color)
    assert_equal("Noto Sans", runs[2].font.name)
  end

  test "rich text size: keyword produces sz val in sharedStrings XML" do
    rt = Xlsxrb.rich_text({ text: "Large text", font: { size: 16, color: "FF0000" } })
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("RT") do |s|
        s.row([rt])
      end
    end

    sst_xml = read_xml_from_xlsx(io.string.b, "xl/sharedStrings.xml")
    assert_include(sst_xml, '<sz val="16"/>')
    assert_include(sst_xml, '<color rgb="FFFF0000"/>')
  end

  test "rich text size: keyword produces sz val in inlineStr XML when shared_strings: false" do
    rt = Xlsxrb.rich_text({ text: "Inline Large text", font: { size: 14, color: "0000FF" } })
    io = StringIO.new
    Xlsxrb.write(io, shared_strings: false) do |w|
      w.sheet("RTInline") do |s|
        s.row([rt])
      end
    end

    sheet_xml = read_xml_from_xlsx(io.string.b, "xl/worksheets/sheet1.xml")
    assert_include(sheet_xml, '<sz val="14"/>')
    assert_include(sheet_xml, '<color rgb="FF0000FF"/>')
  end

  test "conditional formatting dxf supports fill_color: and fill: { color: ... }" do
    io = StringIO.new
    Xlsxrb.write(io) do |w|
      w.sheet("CF") do |s|
        s.row([50])
        s.row([150])
        s.conditional_format("A1:A2", type: :cell_is, operator: :greater_than, formulas: "100",
                                      fill_color: "FFFF00", font: { bold: true, size: 12 })
      end
    end

    styles_xml = read_xml_from_xlsx(io.string.b, "xl/styles.xml")
    assert_include(styles_xml, "<dxf>")
    assert_include(styles_xml, '<sz val="12"/>')
    assert_include(styles_xml, '<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/></patternFill>')
  end

  test "StreamWriter#row raises ArgumentError on Float::INFINITY and Float::NAN" do
    io = StringIO.new
    assert_raises(ArgumentError) do
      Xlsxrb.write(io) do |w|
        w.sheet("Floats") do |s|
          s.row([1.0, Float::INFINITY])
        end
      end
    end

    assert_raises(ArgumentError) do
      Xlsxrb.write(io) do |w|
        w.sheet("Floats") do |s|
          s.row([Float::NAN])
        end
      end
    end

    assert_raises(ArgumentError) do
      Xlsxrb.write(io) do |w|
        w.sheet("Floats") do |s|
          s.row([Xlsxrb.formula("1/0", cached_value: Float::INFINITY)])
        end
      end
    end
  end

  test "sheet.defined_name formats coordinates and bare ranges in in-memory and streaming modes" do
    # In-memory build
    doc = Xlsxrb.build do |w|
      w.sheet("Master's List") do |s|
        s.row(["Header"])
        s.row(["Item 1"])
        s.defined_name("CATEGORIES", range: "A2:A10")
        s.defined_name("FIRST_ITEM", "A2")
        s.defined_name("COORDINATES", columns: 0, rows: 1..4)
        s.defined_name("LOCAL_ITEM", "A2", scope: "Master's List")
        s.defined_name("TAX_RATE", "0.10")
      end
      # Workbook-level defined name
      w.defined_name("GLOBAL_DISCOUNT", "0.05")
    end

    data = Xlsxrb.write(doc)
    workbook_xml = read_xml_from_xlsx(data, "xl/workbook.xml")

    # Global defined names: target sheet is quoted/escaped, NO localSheetId
    assert_include(workbook_xml, '<definedName name="CATEGORIES">&apos;Master&apos;&apos;s List&apos;!$A$2:$A$10</definedName>')
    assert_include(workbook_xml, '<definedName name="FIRST_ITEM">&apos;Master&apos;&apos;s List&apos;!$A$2</definedName>')
    assert_include(workbook_xml, '<definedName name="COORDINATES">&apos;Master&apos;&apos;s List&apos;!$A$2:$A$5</definedName>')
    assert_include(workbook_xml, '<definedName name="TAX_RATE">0.10</definedName>')
    assert_include(workbook_xml, '<definedName name="GLOBAL_DISCOUNT">0.05</definedName>')

    # Local defined name has localSheetId="0"
    assert_include(workbook_xml, '<definedName name="LOCAL_ITEM" localSheetId="0">&apos;Master&apos;&apos;s List&apos;!$A$2</definedName>')

    # Streaming mode
    stream_io = StringIO.new
    Xlsxrb.write(stream_io) do |w|
      w.sheet("StreamSheet") do |s|
        s.row([1, 2, 3])
        s.defined_name("TOTAL_RANGE", "A1:C1")
        s.defined_name("LOCAL_RANGE", "A1:C1", scope: "StreamSheet")
        s.defined_name("DISCOUNT", "0.05")
      end
      w.defined_name("STREAM_GLOBAL", "100")
    end

    stream_wb_xml = read_xml_from_xlsx(stream_io.string.b, "xl/workbook.xml")
    assert_include(stream_wb_xml, '<definedName name="TOTAL_RANGE">&apos;StreamSheet&apos;!$A$1:$C$1</definedName>')
    assert_include(stream_wb_xml, '<definedName name="DISCOUNT">0.05</definedName>')
    assert_include(stream_wb_xml, '<definedName name="STREAM_GLOBAL">100</definedName>')
    assert_include(stream_wb_xml, '<definedName name="LOCAL_RANGE" localSheetId="0">&apos;StreamSheet&apos;!$A$1:$C$1</definedName>')
  end

  test "threaded comments in writer and round-trip via reader and workbook builder" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Task item")
    root_id = "{11111111-2222-3333-4444-555555555555}"
    reply_id = "{66666666-7777-8888-9999-000000000000}"
    writer.add_threaded_comment("A1", "Is this complete?", author: "Alice", id: root_id, timestamp: "2026-06-01T10:00:00Z")
    writer.add_threaded_comment("A1", "Yes, done!", author: "Bob", id: reply_id, parent_id: root_id, done: true, timestamp: "2026-06-01T11:00:00Z")

    xlsx_tempfile = Tempfile.new(["xlsxrb-tc", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    tc_xml = read_xml_from_xlsx(xlsx_path, "xl/threadedComments/threadedComment1.xml")
    assert_match(%r{<ThreadedComments\b[^>]*xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"}, tc_xml)
    assert_include(tc_xml, 'ref="A1"')
    assert_include(tc_xml, 'dT="2026-06-01T10:00:00Z"')
    assert_include(tc_xml, "<text>Is this complete?</text>")
    assert_include(tc_xml, 'parentId="{11111111-2222-3333-4444-555555555555}"')
    assert_include(tc_xml, 'done="true"')
    assert_include(tc_xml, "<text>Yes, done!</text>")

    p_xml = read_xml_from_xlsx(xlsx_path, "xl/persons/person.xml")
    assert_match(%r{<personList\b[^>]*xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"}, p_xml)
    assert_match(/displayName="Alice"/, p_xml)
    assert_match(/displayName="Bob"/, p_xml)

    # Reader API verification
    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    persons = reader.persons
    assert_equal(2, persons.size)
    assert_equal("Alice", persons[0][:display_name])
    assert_equal("Bob", persons[1][:display_name])

    tcs = reader.threaded_comments
    assert_equal(2, tcs.size)
    assert_equal("A1", tcs[0][:ref])
    assert_equal("Alice", tcs[0][:author])
    assert_equal("Is this complete?", tcs[0][:text])
    assert_equal(root_id, tcs[0][:id])

    assert_equal("A1", tcs[1][:ref])
    assert_equal("Bob", tcs[1][:author])
    assert_equal("Yes, done!", tcs[1][:text])
    assert_equal(root_id, tcs[1][:parent_id])
    assert_true(tcs[1][:done])

    # DOM / Elements verification
    doc = Xlsxrb.load(xlsx_path)
    sheet = doc.sheets.first
    assert_equal(2, sheet.threaded_comments.size)
    assert_equal(2, sheet.threaded_comments_at("A1").size)
    assert_equal("Is this complete?", sheet.threaded_comment("A1").text)
    cell = sheet["A1"]
    assert_true(cell.threaded_comment?)
    assert_equal(2, cell.threaded_comments.size)
    assert_equal("Is this complete?", cell.threaded_comment.text)
    assert_equal("Alice", cell.threaded_comment.author)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "threaded comments in streaming mode and workbook builder round-trip" do
    stream_io = StringIO.new
    Xlsxrb.write(stream_io) do |w|
      w.sheet("Report") do |s|
        s.row(["Revenue", 1000])
        s.threaded_comment("B1", "Verified against ERP", author: "Auditor", resolved: true, created: "2026-06-01T12:00:00Z", author_id: "u-auditor")
      end
    end

    stream_bytes = stream_io.string.b
    reader = Xlsxrb::Ooxml::Reader.new(stream_bytes)
    tcs = reader.threaded_comments
    assert_equal(1, tcs.size)
    assert_equal("B1", tcs[0][:ref])
    assert_equal("Auditor", tcs[0][:author])
    assert_equal("Verified against ERP", tcs[0][:text])
    assert_true(tcs[0][:done])

    doc = Xlsxrb.load(StringIO.new(stream_bytes))
    sheet = doc["Report"]
    assert_equal(1, sheet.threaded_comments.size)
    cell = sheet["B1"]
    assert_true(cell.threaded_comment?)
    assert_equal("Auditor", cell.threaded_comment.author)

    # In-memory WorksheetBuilder
    wb = Xlsxrb.build do |book|
      book.sheet("Sheet1") do |ws|
        ws.row(["Quarterly Data"])
        ws.threaded_comment("A1", "Q3 target reviewed", author: "CFO")
      end
    end
    ws = wb.sheets.first
    assert_equal(1, ws.threaded_comments.size)
    assert_equal("CFO", ws.threaded_comment("A1").author)
  end

  test "writes worksheet header/footer VML images via legacyDrawingHF in XSD order without colliding with comments or background picture" do
    png_lh = "\x89PNG\r\n\x1a\nLH_IMAGE".b
    png_rf = "\x89PNG\r\n\x1a\nRF_IMAGE".b
    bg_png = "\x89PNG\r\n\x1a\nBG_IMAGE".b

    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [
        Xlsxrb::Elements::Worksheet.new(
          name: "HeaderFooterSheet",
          rows: [
            Xlsxrb::Elements::Row.new(
              index: 0,
              cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "LogoCell")]
            )
          ],
          comments: [Xlsxrb::Elements::Comment.new(ref: "A1", text: "Note")],
          unmapped_data: {
            header_footer: { odd_header: "&L&G", odd_footer: "&R&G" },
            header_footer_images: [
              Xlsxrb::Elements::HeaderFooterImage.new(position: :left_header, extension: "png", data: png_lh),
              Xlsxrb::Elements::HeaderFooterImage.new(position: :right_footer, extension: "png", data: png_rf)
            ],
            background_image: { extension: "png", data: bg_png }
          }
        )
      ]
    )

    bytes = Xlsxrb.write(wb)
    sheet_xml = read_xml_from_xlsx(StringIO.new(bytes), "xl/worksheets/sheet1.xml")
    assert_match(
      %r{<legacyDrawing r:id="rId\d+"\s*/>.*<legacyDrawingHF r:id="rId\d+"\s*/>.*<picture r:id="rId\d+"\s*/>},
      sheet_xml
    )

    vml_hf_xml = read_xml_from_xlsx(StringIO.new(bytes), "xl/drawings/vmlDrawingHF1.vml")
    assert_match(/<v:shape[^>]*id="LH"/, vml_hf_xml)
    assert_match(/<v:shape[^>]*id="RF"/, vml_hf_xml)

    vml_hf_rels = read_xml_from_xlsx(StringIO.new(bytes), "xl/drawings/_rels/vmlDrawingHF1.vml.rels")
    assert_includes(vml_hf_rels, "../media/hf_image1.png")
    assert_includes(vml_hf_rels, "../media/hf_image2.png")

    reader = Xlsxrb::Ooxml::Reader.new(StringIO.new(bytes))
    assert_equal(png_lh, reader.raw_entry("xl/media/hf_image1.png").b)
    assert_equal(png_rf, reader.raw_entry("xl/media/hf_image2.png").b)
    assert_not_nil(reader.raw_entry("xl/drawings/vmlDrawing1.vml"))
  end

  test "emits t=\"str\" for string formula cached values across all writer paths" do
    f_num_str = Xlsxrb.formula("TEXT(1,\"000\")", cached_value: "001")
    h_num_str = Xlsxrb::Elements::Formula.new(expression: "TEXT(2,\"000\")", cached_value: "002")

    built_wb = Xlsxrb.build do |w|
      w.sheet("S") { |s| s.row([f_num_str, h_num_str]) }
    end
    built_bytes = Xlsxrb.write(built_wb)

    unstyled_stream_bytes = Xlsxrb.write do |w|
      w.sheet("S") { |s| s.row([f_num_str, h_num_str]) }
    end

    styled_stream_bytes = Xlsxrb.write do |w|
      w.style(:bold, bold: true)
      w.sheet("S") { |s| s.row([f_num_str, h_num_str], cell_styles: :bold) }
    end

    [built_bytes, unstyled_stream_bytes, styled_stream_bytes].each do |bytes|
      sheet_xml = read_xml_from_xlsx(StringIO.new(bytes), "xl/worksheets/sheet1.xml")
      assert_match(%r{<c r="A1"[^>]*t="str"><f>[^<]+</f><v>001</v></c>}, sheet_xml)
      assert_match(%r{<c r="B1"[^>]*t="str"><f>[^<]+</f><v>002</v></c>}, sheet_xml)

      loaded = Xlsxrb.load(StringIO.new(bytes))
      assert_equal("001", loaded["S"]["A1"].value)
      assert_equal("002", loaded["S"]["B1"].value)
      assert_equal('TEXT(1,"000")', loaded["S"]["A1"].formula.expression)
      assert_equal('TEXT(2,"000")', loaded["S"]["B1"].formula.expression)
    end
  end

  test "converts Date, Time, and TimeLike formula cached values to serials across all writer paths" do
    d = Date.new(2026, 1, 15)
    t = Time.utc(2026, 1, 15, 12, 0, 0)
    time_like = Data.define(:year, :month, :day, :hour, :min, :sec, :utc_offset) do
      def is_a?(klass)
        klass == Time || super
      end
    end.new(2026, 1, 15, 12, 0, 0, 0)

    [false, true].each do |date1904|
      expected_d = Xlsxrb::Ooxml::Utils.date_to_serial(d, date1904: date1904)
      expected_t = Xlsxrb::Ooxml::Utils.datetime_to_serial(t, date1904: date1904)

      f_date = Xlsxrb.formula("DATE(2026,1,15)", cached_value: d)
      f_time = Xlsxrb.formula("TIME(12,0,0)", cached_value: t)
      f_tl = Xlsxrb.formula("NOW()", cached_value: time_like)

      built_wb = Xlsxrb.build do |w|
        w.workbook_properties(date1904: date1904) if date1904
        w.sheet("S") { |s| s.row([f_date, f_time, f_tl]) }
      end
      built_bytes = Xlsxrb.write(built_wb)

      unstyled_stream = Xlsxrb.write do |w|
        w.workbook_properties(date1904: date1904) if date1904
        w.sheet("S") { |s| s.row([f_date, f_time, f_tl]) }
      end

      styled_stream = Xlsxrb.write do |w|
        w.workbook_properties(date1904: date1904) if date1904
        w.style(:bold, bold: true)
        w.sheet("S") { |s| s.row([f_date, f_time, f_tl], cell_styles: :bold) }
      end

      [built_bytes, unstyled_stream, styled_stream].each do |bytes|
        sheet_xml = read_xml_from_xlsx(StringIO.new(bytes), "xl/worksheets/sheet1.xml")
        refute_match(/<c r="[ABC]1"[^>]*t="str"/, sheet_xml)

        loaded = Xlsxrb.load(StringIO.new(bytes))
        assert_equal(expected_d, loaded["S"]["A1"].value)
        assert_in_delta(expected_t, loaded["S"]["B1"].value, 1e-6)
        assert_in_delta(expected_t, loaded["S"]["C1"].value, 1e-6)
      end
    end
  end

  def read_xml_from_xlsx(xlsx_path, entry_name)
    require "xlsxrb/ooxml/reader"
    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    reader.raw_entry(entry_name)
  end
end
