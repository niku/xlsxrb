# frozen_string_literal: true

require "test_helper"
require "tempfile"

# These tests are in a class of their own so that mutant selects them, and only them, for the
# methods that read a stylesheet.
class StylesheetScanTest < Test::Unit::TestCase
  cover "Xlsxrb::Ooxml::StylesParser.parse"
  cover "Xlsxrb::Ooxml::StylesParser.parse_xml"
  cover "Xlsxrb::Ooxml::StylesParser.scan_plain"

  test "a stylesheet with only elements and attributes is read as the XML parser reads it" do
    parser = Xlsxrb::Ooxml::StylesParser
    scan = ->(xml) { parser.send(:scan_plain, xml)&.result }
    built = Xlsxrb.build do |w|
      w.style(:money, number_format: '"&"#,##0.00 <x>', bold: true, fill: { foreground_color: "FFFF00" })
      w.sheet("S") { |s| s.row([1], cell_styles: :money) }
    end
    xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write(built))) { |zip| zip.read_entry("xl/styles.xml") }
    assert_equal(parser.send(:parse_xml, xml).result, scan.call(xml))
    assert_include(scan.call(xml)[:number_formats].values, '"&"#,##0.00 <x>')

    head = %(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n)
    font = ->(attributes) { %(<styleSheet><fonts count="1"><font><b #{attributes}/></font></fonts></styleSheet>) }
    [font.call(""), font.call('val="0"'), "#{head}#{font.call("")}\n", '<x:styleSheet xmlns:x="u"><x:fonts><x:font><x:i/></x:font></x:fonts></x:styleSheet>',
     '<styleSheet xmlns:m="u" m:Ignorable="q" xml:space="preserve"/>', "<a>#{"<b>" * 255}#{"</b>" * 255}</a>"].each do |document|
      assert_equal(parser.send(:parse_xml, document).result, scan.call(document), document)
    end
    ascii = '<styleSheet><numFmts><numFmt numFmtId="164" formatCode="0.0"/></numFmts></styleSheet>'.encode("US-ASCII")
    assert_equal({ 164 => "0.0" }, scan.call(ascii)[:number_formats])
    assert_equal(Encoding::UTF_8, scan.call(ascii)[:number_formats][164].encoding)
    assert_equal(Encoding::US_ASCII, ascii.encoding)
    assert_true(scan.call(font.call(""))[:fonts].first[:bold])
    assert_false(scan.call(font.call('val="0"'))[:fonts].first[:bold])
  end

  test "a stylesheet with anything else in it is left to the XML parser" do
    scan = ->(xml) { Xlsxrb::Ooxml::StylesParser.send(:scan_plain, xml) }
    ["", " ", "text", "<a>", "<a></b>", "</a>", "<a/><b/>", "<a/>x", "<a>x</a>", "<a><!-- c --></a>", "<!DOCTYPE a><a/>", "<a><![CDATA[x]]></a>", "<a><?p i?></a>",
     "<a b='1'/>", "<a b=1/>", '<a b="1" b="2"/>', '<a b="<"/>', '<a b="&"/>', '<a b="&#65;"/>', '<a b="&c;"/>', "<a b=\"\n\"/>", "<a b=\"\u0001\"/>", '<a b="1"c="2"/>',
     "<x:a/>", '<a x:b="1"/>', '<a></a b="1">', "<a></a/>", '<?xml version="1.0" encoding="Shift_JIS"?><a/>', "<é/>", "<a/>".b, "<a b=\"\xFF\"/>", "<a/>".encode("UTF-16LE"), "<a b=\"\xFF\"/>".dup.force_encoding("US-ASCII"),
     '<x:a xmlns:x="u" xmlns:y="u"></y:a>', '<x:a xmlns:x="u"></a>', '<x:a xmlns:x="u"></x:b>', '<a b="1"><b:c/></a>', '<a bc:d="1"/>', "<a/>\0", "<a/> \0 ", "\0<a/>",
     "#{"<a>" * 257}#{"</a>" * 257}"].each { |xml| assert_nil(scan.call(xml), xml.inspect) }

    commented = "<styleSheet><!-- c --><fonts><font><b/></font></fonts></styleSheet>"
    assert_true(Xlsxrb::Ooxml::StylesParser.parse(commented).fonts.first.bold?)
    assert_raise(Xlsxrb::ParseError) { Xlsxrb::Ooxml::StylesParser.parse("<styleSheet><fonts></styleSheet>") }
    assert_raise(Xlsxrb::ParseError) { Xlsxrb::Ooxml::StylesParser.parse("<styleSheet/>\0") }
    [nil, ""].each { |none| assert_equal(Xlsxrb::Elements::Styles.new, Xlsxrb::Ooxml::StylesParser.parse(none)) }
  end
end

# In a class of its own for the same reason: it covers the methods that attach the hyperlinks and
# the comments of a sheet to its cells.
class CellAttachmentTest < Test::Unit::TestCase
  cover "Xlsxrb.build_rows_from_raw"
  cover "Xlsxrb.comments_by_cell"
  cover "Xlsxrb.threaded_comments_by_cell"

  test "comments are kept under the upper-case reference of their cell" do
    elements = Xlsxrb::Elements
    comment = elements::Comment.new(ref: "a1", text: "first")
    by_cell = Xlsxrb.send(:comments_by_cell, [comment, { ref: "b2", text: "second" }, { text: "nowhere" }])
    assert_equal({ "A1" => comment, "B2" => elements::Comment.new(ref: "b2", text: "second") }, by_cell)
    assert_same(comment, by_cell["A1"])
    assert_equal({ "A1" => comment, "B2" => elements::Comment.new(text: "second") }, Xlsxrb.send(:comments_by_cell, { "a1" => comment, b2: { text: "second" } }))
    assert_same(comment, Xlsxrb.send(:comments_by_cell, { "a1" => comment })["A1"])

    replies = [elements::ThreadedComment.new(ref: "a1", text: "one"), { ref: "B2", text: "two" }, { ref: "A1", text: "three" }, { text: "nowhere" }]
    texts = ->(comments) { Xlsxrb.send(:threaded_comments_by_cell, comments).transform_values { |list| list.map { |item| [item.class, item.text] } } }
    type = elements::ThreadedComment
    assert_same(replies.first, Xlsxrb.send(:threaded_comments_by_cell, replies)["A1"].first)
    assert_equal({ "A1" => [[type, "one"], [type, "three"]], "B2" => [[type, "two"]] }, texts.call(replies))
    assert_equal({ "A1" => [[type, "one"], [type, "two"]], "B2" => [[type, "nowhere"]], "C3" => [] }, texts.call({ "a1" => replies.first(2), b2: replies.last(1), "C3" => nil }))
  end

  test "the rows of a sheet get the attachments of their own cells" do
    xml = '<c r="A1" s="1"><v>1.5</v></c><c r="B1" t="s"><v>0</v></c>'
    styles = Xlsxrb::Elements::Styles.new(cell_formats: [{ number_format_id: 0 }, { number_format_id: 14 }])
    stream_row = lambda do |index, date1904|
      bytes = xml.gsub("1\" ", "#{index + 1}\" ").b
      Xlsxrb::StreamRow.fast_create(index, bytes, 0, bytes.bytesize, ["text"], "", 20.0, true, true, 2, 3, styles, date1904, true)
    end
    links = [["A2", "https://example.com/"], ["bad", "https://example.com/bad"]].map { |ref, url| Xlsxrb::Elements::Hyperlink.new(ref: ref, url: url) }
    build = lambda do |raw_rows, date1904: false|
      Xlsxrb.send(:build_rows_from_raw, raw_rows, links, [{ ref: "B3", text: "note" }],
                  [{ ref: "A4", text: "reply" }], styles, date1904: date1904)
    end

    raw_rows = Array.new(5) { |index| stream_row.call(index, false) }
    rows = build.call(raw_rows)
    assert_equal([Xlsxrb::Elements::Row], rows.map(&:class).uniq)
    assert_equal([0, 1, 2, 3, 4], rows.map(&:index))
    assert_equal([[1.5, "text"]] * 5, rows.map(&:values))
    assert_equal([[20.0, true, true, true, 2, 3]], rows.map { |row| [row.height, row.hidden?, row.custom_height?, row.collapsed?, row.outline_level, row.style_index] }.uniq)
    attached = rows.flat_map(&:cells).filter_map { |cell| [cell.ref, cell.hyperlink&.url, cell.comment&.text, cell.threaded_comments.map(&:text)] if cell.hyperlink || cell.comment || cell.threaded_comments.any? }
    assert_equal([["A2", "https://example.com/", nil, []], ["B3", nil, "note", []], ["A4", nil, nil, ["reply"]]], attached)

    assert_equal([Date.new(1900, 1, 1), "text"], build.call([stream_row.call(0, false)]).first.values(type_cast: true))
    [[false, true], [true, true]].each do |stored, asked|
      assert_equal([true, true], build.call([stream_row.call(0, stored)], date1904: asked).first.cells.map(&:date1904?))
    end
    ready = Xlsxrb::Elements::Row.new(index: 7)
    from_hash = { index: 1, cells: [{ ref: "A2", value: 5, style_index: 1 }], attrs: { height: 9.0 } }
    kept, converted = build.call([ready, from_hash])
    assert_same(ready, kept)
    assert_equal([1, 9.0, [5], "https://example.com/"], [converted.index, converted.height, converted.values, converted.cells.first.hyperlink.url])
    assert_equal([Date.new(1900, 1, 5)], build.call([from_hash]).first.values(type_cast: true))
  end
end

class ReaderTest < Test::Unit::TestCase
  test "reads inline string written by writer" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "hello" }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads multiple inline string cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("B2", "world")
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "hello", "B2" => "world" }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads multiple inline string cells in the same row" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("B1", "world")
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "hello", "B1" => "world" }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads from raw bytes in UTF-8 encoding without Encoding::CompatibilityError" do
    Dir.mktmpdir do |dir|
      file = File.join(dir, "test.xlsx")
      Xlsxrb.write(file) do |w|
        w.sheet("Sheet1") { |s| s.row(%w[Hello World]) }
      end

      utf8_buffer = File.binread(file).force_encoding(Encoding::UTF_8)
      wb = Xlsxrb.load(StringIO.new(utf8_buffer))
      assert_equal("Hello", wb.sheets.first.row_at(0)[0].value)
    end
  end

  test "preserves seeded shared_strings on Elements::Workbook when written" do
    Dir.mktmpdir do |dir|
      file = File.join(dir, "seeded_sst.xlsx")
      wb = Xlsxrb::Elements::Workbook.new(
        sheets: [
          Xlsxrb::Elements::Worksheet.new(
            name: "S",
            rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Beta")])]
          )
        ],
        shared_strings: %w[Alpha Beta]
      )
      Xlsxrb.write(file, wb)

      entries = Xlsxrb::Ooxml::ZipReader.open(file, &:read_all)
      sst_xml = entries["xl/sharedStrings.xml"]
      assert_operator sst_xml.index("Alpha"), :<, sst_xml.index("Beta")
    end
  end

  test "round-trips cells with multi-letter column references" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("AA1", "third")
    writer.set_cell("B1", "second")
    writer.set_cell("A1", "first")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "first", "B1" => "second", "AA1" => "third" }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips numeric cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 42)
    writer.set_cell("B1", 3.14)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => 42, "B1" => 3.14 }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips boolean cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", true)
    writer.set_cell("B1", false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => true, "B1" => false }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads boolean cells with true/false string payloads and 1/0 values" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="b"><v>1</v></c>
            <c r="B1" t="b"><v>0</v></c>
            <c r="C1" t="b"><v>true</v></c>
            <c r="D1" t="b"><v>TRUE</v></c>
            <c r="E1" t="b"><v>false</v></c>
            <c r="F1" t="b"><v>FALSE</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    buf = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(buf) do |z|
      z.add_entry("[Content_Types].xml", %(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>))
      z.add_entry("_rels/.rels", %(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>))
      z.add_entry("xl/workbook.xml", %(<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>))
      z.add_entry("xl/_rels/workbook.xml.rels", %(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>))
      z.add_entry("xl/worksheets/sheet1.xml", xml)
    end
    buf.rewind

    wb = Xlsxrb.load(buf)
    sheet = wb.sheet(0)
    assert_equal(true, sheet["A1"].value)
    assert_equal(false, sheet["B1"].value)
    assert_equal(true, sheet["C1"].value)
    assert_equal(true, sheet["D1"].value)
    assert_equal(false, sheet["E1"].value)
    assert_equal(false, sheet["F1"].value)

    buf.rewind
    rows = []
    Xlsxrb.read(buf) do |sheet|
      sheet.each_row do |row|
        rows << row
      end
    end
    assert_equal([true, false, true, true, false, false], rows.first.map(&:value))
  end

  test "round-trips empty string cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "")
    writer.set_cell("B1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "", "B1" => "hello" }, reader.cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips formula cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.set_cell("A3", Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A2)", cached_value: "30"))
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    assert_equal(10, cells["A1"])
    assert_equal(20, cells["A2"])
    assert_instance_of(Xlsxrb::Elements::Formula, cells["A3"])
    assert_equal("SUM(A1:A2)", cells["A3"].expression)
    assert_equal("30", cells["A3"].cached_value)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips multiple sheets" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Data")
    writer.set_cell("A1", "main", sheet: "Sheet1")
    writer.set_cell("A1", "data", sheet: "Data")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal(%w[Sheet1 Data], reader.sheet_names)
    assert_equal({ "A1" => "main" }, reader.cells)
    assert_equal({ "A1" => "main" }, reader.cells(sheet: "Sheet1"))
    assert_equal({ "A1" => "data" }, reader.cells(sheet: "Data"))
    assert_equal({ "A1" => "main" }, reader.cells(sheet: 0))
    assert_equal({ "A1" => "data" }, reader.cells(sheet: 1))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips column widths" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_column_width("A", 20.0)
    writer.set_column_width("C", 15.5)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A" => 20.0, "C" => 15.5 }, reader.columns)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips row attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_row_height(1, 25.0)
    writer.set_row_hidden(3)
    writer.set_row_style(5, 0)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    row_attrs = reader.row_attributes
    assert_in_delta(25.0, row_attrs[1][:height], 0.01)
    assert_equal(true, row_attrs[3][:hidden])
    assert_equal(0, row_attrs[5][:style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips merge cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.merge("A1:B2")
    writer.merge("C3:D4")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal(%w[A1:B2 C3:D4], reader.merged_cells)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips hyperlinks" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Example")
    writer.hyperlink("A1", "https://example.com")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => { url: "https://example.com" } }, reader.hyperlinks)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips hyperlinks with display tooltip and location" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Example")
    writer.hyperlink("A1", "https://example.com", display: "Example Site", tooltip: "Click to visit")
    writer.set_cell("B1", "Page")
    writer.hyperlink("B1", "https://example.com/page", location: "Sheet2!A1")
    writer.set_cell("C1", "Internal")
    writer.hyperlink("C1", location: "Sheet1!D1")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    expected = {
      "A1" => { url: "https://example.com", display: "Example Site", tooltip: "Click to visit" },
      "B1" => { url: "https://example.com/page", location: "Sheet2!A1" },
      "C1" => { location: "Sheet1!D1" }
    }
    assert_equal(expected, reader.hyperlinks)

    # Also verify via Xlsxrb.read (StreamSheet and loaded Elements::Worksheet)
    Xlsxrb.read(xlsx_path) do |sheet|
      held = expected.map { |ref, link| { **link, ref: ref } }
      assert_equal(held, sheet.hyperlinks.map(&:to_h))
      assert_equal(held[0], sheet.hyperlink("A1").to_h)
      assert_equal(held[1], sheet.hyperlink("B1").to_h)
      assert_nil(sheet.hyperlink("D1"))

      doc = sheet.load
      assert_equal(held, doc.hyperlinks.map(&:to_h))
      assert_true(doc["A1"].hyperlink?)
      assert_equal("https://example.com", doc["A1"].url)
      assert_equal(held[0], doc["A1"].hyperlink.to_h)
      assert_true(doc["B1"].hyperlink?)
      assert_equal("https://example.com/page", doc["B1"].url)
      assert_true(doc["C1"].hyperlink?)
      assert_equal("Sheet1!D1", doc["C1"].url)
    end
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell number formats" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fmt_id = writer.add_number_format("0.00")
    writer.set_cell("A1", 3.14)
    writer.set_cell_format("A1", fmt_id)
    writer.set_cell("B1", 42)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ "A1" => "0.00" }, reader.cell_formats)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "resolves built-in number formats from numFmtId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    builtin_date_style = writer.add_cell_style(number_format_id: 14)
    builtin_text_style = writer.add_cell_style(number_format_id: 49)
    writer.set_cell("A1", 45_292)
    writer.set_cell_style("A1", builtin_date_style)
    writer.set_cell("B1", "text")
    writer.set_cell_style("B1", builtin_text_style)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal("mm-dd-yy", reader.cell_formats["A1"])
    assert_equal("@", reader.cell_formats["B1"])
    cs = reader.cell_styles
    assert_equal("mm-dd-yy", cs["A1"][:num_fmt])
    assert_equal("@", cs["B1"][:num_fmt])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips Date cells" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Date.new(2024, 1, 15))
    writer.set_cell("B1", 42)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    assert_equal(Date.new(2024, 1, 15), cells["A1"])
    assert_equal(42, cells["B1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "serial_to_date and date_to_serial round-trip" do
    date = Date.new(2024, 6, 15)
    serial = Xlsxrb::Ooxml::Utils.date_to_serial(date)
    assert_equal(date, Xlsxrb::Ooxml::Utils.serial_to_date(serial))

    # Excel epoch: Jan 1, 1900 = serial 1
    assert_equal(1, Xlsxrb::Ooxml::Utils.date_to_serial(Date.new(1900, 1, 1)))
    assert_equal(Date.new(1900, 1, 1), Xlsxrb::Ooxml::Utils.serial_to_date(1))
  end

  test "date_pattern? does not misidentify color tags like [Red] as dates" do
    reader = Xlsxrb::Ooxml::Reader.new("dummy.xlsx")
    assert_false(reader.send(:date_pattern?, "[Red]#,##0"))
    assert_false(reader.send(:date_pattern?, "[Green]#,##0.00;[Red]-#,##0.00"))
    assert_true(reader.send(:date_pattern?, "yyyy-mm-dd"))
    assert_true(reader.send(:date_pattern?, "[$-409]yyyy/mm/dd"))
    assert_true(reader.send(:date_pattern?, "[h]:mm:ss"))
  end

  test "round-trips auto filter" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.set_auto_filter("A1:B10")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal("A1:B10", reader.auto_filter)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips core properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.core_property(:title, "My Workbook")
    writer.core_property(:creator, "Test User")
    writer.core_property(:created, "2024-01-15T00:00:00Z")
    writer.core_property(:modified, "2024-01-16T12:00:00Z")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.core_properties
    assert_equal("My Workbook", props[:title])
    assert_equal("Test User", props[:creator])
    assert_equal(Time.utc(2024, 1, 15, 0, 0, 0), props[:created])
    assert_equal(Time.utc(2024, 1, 16, 12, 0, 0), props[:modified])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips app properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.app_property(:application, "Xlsxrb")
    writer.app_property(:app_version, "1.0.0")
    writer.app_property(:heading_pairs, [["Worksheets", 1]])
    writer.app_property(:titles_of_parts, ["Sheet1"])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.app_properties
    assert_equal("Xlsxrb", props[:application])
    assert_equal("1.0.0", props[:app_version])
    assert_equal([["Worksheets", 1]], props[:heading_pairs])
    assert_equal(["Sheet1"], props[:titles_of_parts])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips all SpreadsheetML extended app properties across Ooxml, build, and stream writers" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-app-props", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.app_property(:app_name, "Xlsxrb")
    writer.app_property(:app_version, "16.0300")
    writer.app_property(:document_security, 0)
    writer.app_property(:scale_crop, false)
    writer.app_property(:heading_pairs, [["Worksheets", 1]])
    writer.app_property(:titles_of_parts, ["Sheet1"])
    writer.app_property(:manager, "Alice Manager")
    writer.app_property(:company, "Acme Corp")
    writer.app_property(:links_up_to_date, true)
    writer.app_property(:shared_document, false)
    writer.app_property(:hyperlink_base, "https://example.com/")
    writer.app_property(:hyperlinks_changed, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.app_properties
    assert_equal("Xlsxrb", props[:app_name])
    assert_equal("16.0300", props[:app_version])
    assert_equal(0, props[:document_security])
    assert_equal(false, props[:scale_crop])
    assert_equal([["Worksheets", 1]], props[:heading_pairs])
    assert_equal(["Sheet1"], props[:titles_of_parts])
    assert_equal("Alice Manager", props[:manager])
    assert_equal("Acme Corp", props[:company])
    assert_equal(true, props[:links_up_to_date])
    assert_equal(false, props[:shared_document])
    assert_equal("https://example.com/", props[:hyperlink_base])
    assert_equal(true, props[:hyperlinks_changed])

    built = Xlsxrb.build do |w|
      w.app_properties(
        app_name: "XlsxrbBuild",
        app_version: "1.2.3",
        document_security: 4,
        scale_crop: true,
        heading_pairs: [["Worksheets", 1]],
        titles_of_parts: ["Data"],
        manager: "Bob Manager",
        company: "Beta LLC",
        links_up_to_date: false,
        shared_document: true,
        hyperlink_base: "https://build.example/",
        hyperlinks_changed: false
      )
      w.sheet("Data") { |s| s.row(["ok"]) }
    end
    loaded_build = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
    app = loaded_build.app_properties
    assert_equal("XlsxrbBuild", app.app_name)
    assert_equal("1.2.3", app.app_version)
    assert_equal(4, app.document_security)
    assert_true(app.scale_crop?)
    assert_equal([["Worksheets", 1]], app.heading_pairs)
    assert_equal(["Data"], app.titles_of_parts)
    assert_equal("Bob Manager", app.manager)
    assert_equal("Beta LLC", app.company)
    assert_false(app.links_up_to_date?)
    assert_true(app.shared_document?)
    assert_equal("https://build.example/", app.hyperlink_base)
    assert_false(app.hyperlinks_changed?)

    stream_bytes = Xlsxrb.write do |w|
      w.app_properties(
        application: "XlsxrbStream",
        app_version: "2.0",
        document_security: 0,
        scale_crop: false,
        manager: "Carol",
        company: "Gamma",
        links_up_to_date: true,
        shared_document: false,
        hyperlink_base: "https://stream.example/",
        hyperlinks_changed: true
      )
      w.sheet("S1") { |s| s.row(["v"]) }
    end
    loaded_stream = Xlsxrb.load(StringIO.new(stream_bytes))
    sapp = loaded_stream.app_properties
    assert_equal("XlsxrbStream", sapp.app_name)
    assert_equal(0, sapp.document_security)
    assert_false(sapp.scale_crop?)
    assert_true(sapp.links_up_to_date?)
    assert_false(sapp.shared_document?)
    assert_equal("https://stream.example/", sapp.hyperlink_base)
    assert_true(sapp.hyperlinks_changed?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook properties and views" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Data")
    writer.set_cell("A1", "hello", sheet: "Sheet1")
    writer.set_workbook_property(:date1904, false)
    writer.set_workbook_property(:default_theme_version, 166_925)
    writer.set_workbook_view(:active_tab, 1)
    writer.set_workbook_view(:first_sheet, 0)
    writer.set_calc_property(:calc_id, 191_029)
    writer.set_calc_property(:full_calculation_on_load, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    wp = reader.workbook_properties
    assert_equal(false, wp[:date1904])
    assert_equal(166_925, wp[:default_theme_version])

    wv = reader.workbook_views
    assert_equal(1, wv[:active_tab])
    assert_equal(0, wv[:first_sheet])

    cp = reader.calculation_properties
    assert_equal(191_029, cp[:calc_id])
    assert_equal(true, cp[:full_calculation_on_load])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheet states" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Hidden")
    writer.add_sheet("VeryHidden")
    writer.set_cell("A1", "main", sheet: "Sheet1")
    writer.set_sheet_state("Hidden", :hidden)
    writer.set_sheet_state("VeryHidden", :very_hidden)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    states = reader.sheet_states
    assert_equal(:visible, states["Sheet1"])
    assert_equal(:hidden, states["Hidden"])
    assert_equal(:very_hidden, states["VeryHidden"])

    loaded_wb = Xlsxrb.load(xlsx_path)
    assert_equal(:visible, loaded_wb["Sheet1"].state)
    assert_true(loaded_wb["Sheet1"].visible?)
    assert_false(loaded_wb["Sheet1"].hidden?)
    assert_equal(:hidden, loaded_wb["Hidden"].state)
    assert_false(loaded_wb["Hidden"].visible?)
    assert_true(loaded_wb["Hidden"].hidden?)
    assert_equal(:very_hidden, loaded_wb["VeryHidden"].state)
    assert_true(loaded_wb["VeryHidden"].hidden?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips defined names" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_sheet("Data")
    writer.set_cell("A1", "hello", sheet: "Sheet1")
    writer.add_defined_name("MyRange", "Sheet1!$A$1:$B$10")
    writer.add_defined_name("LocalName", "Data!$C$1", sheet: "Data")
    writer.add_defined_name("HiddenName", "42", hidden: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dns = reader.defined_names
    assert_equal(3, dns.size)

    assert_equal("MyRange", dns[0][:name])
    assert_equal("Sheet1!$A$1:$B$10", dns[0][:value])
    assert_nil(dns[0][:local_sheet_id])
    assert_equal(false, dns[0][:hidden])

    assert_equal("LocalName", dns[1][:name])
    assert_equal(1, dns[1][:local_sheet_id])

    assert_equal("HiddenName", dns[2][:name])
    assert_equal(true, dns[2][:hidden])
    assert_equal("42", dns[2][:value])

    loaded_wb = Xlsxrb.load(xlsx_path)
    assert_equal(3, loaded_wb.defined_names.size)
    assert_equal("Sheet1!$A$1:$B$10", loaded_wb.defined_name("MyRange").value)
    assert_equal("Data!$C$1", loaded_wb.defined_name("LocalName", scope: "Data").value)
    assert_equal("42", loaded_wb.defined_name("HiddenName").value)
    assert_true(loaded_wb.defined_name("HiddenName").hidden?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheet properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_property(:tab_color, "FF0000FF")
    writer.set_sheet_property(:summary_below, false)
    writer.set_sheet_property(:summary_right, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal("FF0000FF", props[:tab_color])
    assert_equal(false, props[:summary_below])
    assert_equal(true, props[:summary_right])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dimension" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("B2", "hello")
    writer.set_cell("D5", "world")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal("B2:D5", reader.dimension)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheet format properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_format(:default_row_height, 18.0)
    writer.set_sheet_format(:default_col_width, 12.5)
    writer.set_sheet_format(:base_col_width, 10)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fmt = reader.sheet_format
    assert_equal(18.0, fmt[:default_row_height])
    assert_equal(12.5, fmt[:default_col_width])
    assert_equal(10, fmt[:base_col_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips row outline level and collapsed" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_row_outline_level(2, 1)
    writer.set_row_collapsed(3)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    attrs = reader.row_attributes
    assert_equal(1, attrs[2][:outline_level])
    assert_equal(true, attrs[3][:collapsed])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips column attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_column_attribute("B", :hidden, true)
    writer.set_column_attribute("C", :outline_level, 2)
    writer.set_column_attribute("C", :collapsed, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ca = reader.column_attributes
    assert_equal(true, ca["B"][:hidden])
    assert_equal(2, ca["C"][:outline_level])
    assert_equal(true, ca["C"][:collapsed])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheet view properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_view(:show_grid_lines, false)
    writer.set_sheet_view(:zoom_scale, 150)
    writer.set_sheet_view(:right_to_left, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sv = reader.sheet_view
    assert_equal(false, sv[:show_grid_lines])
    assert_equal(150, sv[:zoom_scale])
    assert_equal(true, sv[:right_to_left])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips freeze pane" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_freeze_pane(row: 1, col: 1)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fp = reader.freeze_pane
    assert_equal(1, fp[:row])
    assert_equal(1, fp[:col])
    assert_equal(:frozen, fp[:state])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips selection" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_selection("B2", sqref: "B2:C3")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sel = reader.selection
    assert_equal("B2", sel[:active_cell])
    assert_equal("B2:C3", sel[:sqref])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips print options and page margins" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_print_option(:grid_lines, true)
    writer.set_print_option(:horizontal_centered, true)
    writer.set_page_margins(left: 0.7, right: 0.7, top: 0.75, bottom: 0.75)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    po = reader.print_options
    assert_equal(true, po[:grid_lines])
    assert_equal(true, po[:horizontal_centered])

    pm = reader.page_margins
    assert_in_delta(0.7, pm[:left], 0.001)
    assert_in_delta(0.75, pm[:top], 0.001)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips page setup and header footer" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_page_setup(:orientation, "landscape")
    writer.set_page_setup(:paper_size, 9)
    writer.set_header_footer(:odd_header, "&CPage &P")
    writer.set_header_footer(:odd_footer, "&CFooter")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ps = reader.page_setup
    assert_equal("landscape", ps[:orientation])
    assert_equal(9, ps[:paper_size])

    hf = reader.header_footer
    assert_equal("&CPage &P", hf[:odd_header])
    assert_equal("&CFooter", hf[:odd_footer])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips row and col breaks" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_row_break(10)
    writer.add_row_break(20)
    writer.add_col_break(5)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal([10, 20], reader.row_breaks.map { |b| b[:id] })
    assert_equal([5], reader.col_breaks.map { |b| b[:id] })
    assert_equal(true, reader.row_breaks.first[:manual])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips filter columns" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_auto_filter("A1:C10")
    writer.add_filter_column(0, { type: :filters, values: %w[A B] })
    writer.add_filter_column(1, { type: :custom, operator: "greaterThan", value: "100" })
    writer.add_filter_column(2, { type: :top10, top: true, percent: false, value: 5 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fc = reader.filter_columns
    assert_equal(:filters, fc[0][:type])
    assert_equal(%w[A B], fc[0][:values])
    assert_equal(:custom, fc[1][:type])
    assert_equal("greaterThan", fc[1][:operator])
    assert_equal("100", fc[1][:value])
    assert_equal(:top10, fc[2][:type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sort state" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sort_state("A1:B10", [{ ref: "A1:A10" }, { ref: "B1:B10", descending: true }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ss = reader.sort_state
    assert_equal("A1:B10", ss[:ref])
    assert_equal(2, ss[:conditions].size)
    assert_equal("A1:A10", ss[:conditions][0][:ref])
    assert_equal(true, ss[:conditions][1][:descending])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data validations" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_data_validation("A1:A100", type: "whole", operator: "between",
                                          formula1: "1", formula2: "100",
                                          show_error_message: true, error: "Must be 1-100")
    writer.add_data_validation("B1:B100", type: "list", formula1: '"Yes,No"',
                                          show_input_message: true, prompt: "Choose one")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dvs = reader.data_validations
    assert_equal(2, dvs.size)
    assert_equal("A1:A100", dvs[0][:sqref])
    assert_equal("whole", dvs[0][:type])
    assert_equal("between", dvs[0][:operator])
    assert_equal("1", dvs[0][:formula1])
    assert_equal("100", dvs[0][:formula2])
    assert_equal(true, dvs[0][:show_error_message])
    assert_equal("Must be 1-100", dvs[0][:error])
    assert_equal("B1:B100", dvs[1][:sqref])
    assert_equal("list", dvs[1][:type])
    assert_equal(true, dvs[1][:show_input_message])
    assert_equal("Choose one", dvs[1][:prompt])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data validation deep attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 50)
    writer.add_data_validation("A1:A100", type: "whole", operator: "between",
                                          formula1: "1", formula2: "100",
                                          allow_blank: true,
                                          error_style: "warning",
                                          error_title: "Bad Value",
                                          error: "Please enter 1-100",
                                          show_error_message: true,
                                          prompt_title: "Input Needed",
                                          prompt: "Enter a number",
                                          show_input_message: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dvs = reader.data_validations
    assert_equal(1, dvs.size)
    dv = dvs[0]
    assert_equal(true, dv[:allow_blank])
    assert_equal("warning", dv[:error_style])
    assert_equal("Bad Value", dv[:error_title])
    assert_equal("Please enter 1-100", dv[:error])
    assert_equal("Input Needed", dv[:prompt_title])
    assert_equal("Enter a number", dv[:prompt])
    assert_equal(true, dv[:show_error_message])
    assert_equal(true, dv[:show_input_message])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cellStyleXfs and named cell styles" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(bold: true, size: 14, name: "Arial")
    writer.add_named_cell_style(name: "Heading1", font_id: fid, builtin_id: 1)
    writer.set_cell("A1", "Hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    csxfs = reader.cell_style_formats
    assert_equal(2, csxfs.size)
    assert_equal(fid, csxfs[1][:font_id])

    ncs = reader.named_cell_styles
    assert_equal(2, ncs.size)
    assert_equal("Normal", ncs[0][:name])
    assert_equal(0, ncs[0][:builtin_id])
    assert_equal("Heading1", ncs[1][:name])
    assert_equal(1, ncs[1][:cell_style_format_id])
    assert_equal(1, ncs[1][:builtin_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "resolves cellXf xfId linkage through cellStyleXfs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    style_xf_id = writer.add_named_cell_style(name: "DateBase", number_format_id: 14)
    cell_xf_id = writer.add_cell_style(cell_style_format_id: style_xf_id)
    writer.set_cell("A1", 45_292)
    writer.set_cell_style("A1", cell_xf_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal("mm-dd-yy", reader.cell_formats["A1"])
    assert_equal("mm-dd-yy", reader.cell_styles["A1"][:num_fmt])
    assert_equal(Date.new(2024, 1, 1), reader.cells["A1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips conditional formatting rules" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(4, cfs.size)

    assert_equal("A1:A10", cfs[0][:sqref])
    assert_equal("cellIs", cfs[0][:type])
    assert_equal("greaterThan", cfs[0][:operator])
    assert_equal(1, cfs[0][:priority])
    assert_equal(0, cfs[0][:differential_format_id])
    assert_equal(["100"], cfs[0][:formulas])

    assert_equal("colorScale", cfs[1][:type])
    assert_equal(2, cfs[1][:color_scale][:thresholds].size)
    assert_equal(:min, cfs[1][:color_scale][:thresholds][0][:type])
    assert_equal([Xlsxrb::Elements::Color.new(rgb: "FF0000FF"), Xlsxrb::Elements::Color.new(rgb: "FFFF0000")], cfs[1][:color_scale][:colors])

    assert_equal("dataBar", cfs[2][:type])
    assert_equal(2, cfs[2][:data_bar][:thresholds].size)
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF638EC6"), cfs[2][:data_bar][:color])

    assert_equal("iconSet", cfs[3][:type])
    assert_equal("3TrafficLights1", cfs[3][:icon_set][:icon_style])
    assert_equal(3, cfs[3][:icon_set][:thresholds].size)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dataBar deep attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 50)
    writer.add_conditional_format("A1:A10", type: :data_bar, priority: 1,
                                            data_bar: {
                                              thresholds: [{ type: :min }, { type: :max }],
                                              color: "FF638EC6",
                                              min_length: 5, max_length: 90, show_value: false
                                            })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
    db = cfs[0][:data_bar]
    assert_equal(5, db[:min_length])
    assert_equal(90, db[:max_length])
    assert_equal(false, db[:show_value])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips iconSet deep attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 50)
    writer.add_conditional_format("A1:A10", type: :icon_set, priority: 1,
                                            icon_set: {
                                              icon_style: :three_arrows,
                                              thresholds: [{ type: :percent, value: "0" },
                                                           { type: :percent, value: "33" },
                                                           { type: :percent, value: "67" }],
                                              reverse: true, show_value: false
                                            })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
    is = cfs[0][:icon_set]
    assert_equal("3Arrows", is[:icon_style])
    assert_equal(true, is[:reverse])
    assert_equal(false, is[:show_value])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell styles with fonts fills and borders" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(bold: true, size: 14, name: "Arial", color: "FFFF0000")
    fill_id = writer.add_fill(pattern_type: "solid", foreground_color: "FF00FF00")
    brd_id = writer.add_border(left: { style: "thin", color: "FF000000" },
                               right: { style: "thin" },
                               top: { style: "thin" },
                               bottom: { style: "thin" })
    style_id = writer.add_cell_style(font_id: fid, fill_id: fill_id, border_id: brd_id)
    writer.set_cell("A1", "styled")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    assert_equal(true, cs["A1"][:font][:bold])
    assert_equal(14.0, cs["A1"][:font][:size])
    assert_equal("FFFF0000", cs["A1"][:font][:color])
    assert_equal("solid", cs["A1"][:fill][:pattern_type])
    assert_equal("FF00FF00", cs["A1"][:fill][:foreground_color])
    assert_equal("thin", cs["A1"][:border][:left][:style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dxf entries" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_dxf(font: { bold: true, color: "FFFF0000" },
                   fill: { pattern_type: "solid", foreground_color: "FFFFFF00" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    differential_formats = reader.differential_formats
    assert_equal(1, differential_formats.size)
    assert_equal(true, differential_formats[0][:font][:bold])
    assert_equal("FFFF0000", differential_formats[0][:font][:color])
    assert_equal("solid", differential_formats[0][:fill][:pattern_type])
    assert_equal("FFFFFF00", differential_formats[0][:fill][:foreground_color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tables" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.set_cell("A2", "Alice")
    writer.set_cell("B2", 30)
    writer.add_table("A1:B2", columns: %w[Name Age])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    assert_equal(1, tbls.size)
    assert_equal("A1:B2", tbls[0][:ref])
    assert_equal([{ id: 1, name: "Name" }, { id: 2, name: "Age" }], tbls[0][:columns])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips table with totals row and enhanced columns" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.set_cell("C1", "Tax")
    writer.add_table("A1:C5", columns: [
                       "Item",
                       { name: "Price", totals_row_function: "sum" },
                       { name: "Tax", calculated_column_formula: "[Price]*0.1" }
                     ], totals_row_count: 1, style_info: { name: "TableStyleLight1", show_row_stripes: false })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    assert_equal(1, tbls.size)
    assert_equal(1, tbls[0][:totals_row_count])
    assert_equal("sum", tbls[0][:columns][1][:totals_row_function])
    assert_equal("[Price]*0.1", tbls[0][:columns][2][:calculated_column_formula])
    assert_equal("TableStyleLight1", tbls[0][:style_info][:name])
    assert_equal(false, tbls[0][:style_info][:show_row_stripes])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tableColumn extended attributes (totalsRowLabel, dxfIds, dataCellStyle)" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.add_table("A1:B5", columns: [
                       { name: "Item", totals_row_label: "Total", header_row_differential_format_id: 1 },
                       { name: "Price", totals_row_function: "sum", data_differential_format_id: 2,
                         totals_row_differential_format_id: 3, data_cell_style: "Currency" }
                     ], totals_row_count: 1)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    cols = tbls[0][:columns]
    assert_equal("Total", cols[0][:totals_row_label])
    assert_equal(1, cols[0][:header_row_differential_format_id])
    assert_equal(2, cols[1][:data_differential_format_id])
    assert_equal(3, cols[1][:totals_row_differential_format_id])
    assert_equal("Currency", cols[1][:data_cell_style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips totalsRowFormula in table column" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Item")
    writer.set_cell("B1", "Price")
    writer.add_table("A1:B5", columns: [
                       "Item",
                       { name: "Price", totals_row_function: "custom",
                         totals_row_formula: "SUBTOTAL(109,[Price])" }
                     ], totals_row_count: 1)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    cols = tbls[0][:columns]
    assert_equal("custom", cols[1][:totals_row_function])
    assert_equal("SUBTOTAL(109,[Price])", cols[1][:totals_row_formula])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "parses and round-trips table totalsRowShown attribute" do
    xlsx_bytes = Xlsxrb.write do |wb|
      wb.sheet("S1") do |s|
        s.row(["Name", "Value", nil, "Name", "Value"])
        s.row(["A", 10])
        s.row(["B", 2])
        s.table("A1:B2", name: "TFalse", columns: %w[Name Value], totals_row_shown: false)
        s.table("D1:E3", name: "TTrue", columns: %w[Name Value], totals_row_shown: true)
      end
    end

    loaded = Xlsxrb.load(StringIO.new(xlsx_bytes))
    tables = loaded.sheet(0).tables
    assert_equal(false, tables[0].totals_row_shown?)
    assert_equal(true, tables[1].totals_row_shown?)

    Xlsxrb.read(StringIO.new(xlsx_bytes)) do |stream_sheet|
      s_tables = stream_sheet.tables
      assert_equal(false, s_tables[0].totals_row_shown?)
      assert_equal(true, s_tables[1].totals_row_shown?)
    end

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Value")
    writer.add_table("A1:B2", columns: %w[Name Value], totals_row_shown: true)
    writer_bytes = Tempfile.create(["xlsxrb-trs", ".xlsx"]) do |f|
      f.close
      writer.write(f.path)
      File.binread(f.path)
    end

    Xlsxrb.read(StringIO.new(writer_bytes)) do |stream_sheet|
      assert_equal(true, stream_sheet.tables[0].totals_row_shown?)
    end

    Tempfile.create(["xlsxrb-trs-reader", ".xlsx"]) do |f|
      f.binmode
      f.write(writer_bytes)
      f.flush
      tbl = Xlsxrb::Ooxml::Reader.new(f.path).tables.first
      assert_equal(true, tbl[:totals_row_shown])
    end
  end

  test "round-trips chart with multiple series and axis titles" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.set_cell("C1", 20)
    writer.add_chart(type: :bar,
                     title: "Multi",
                     series: [{ categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$B$1:$B$3" },
                              { categories: "Sheet1!$A$1:$A$3", values: "Sheet1!$C$1:$C$3" }],
                     legend: { position: "b" },
                     data_labels: { show_value: true },
                     category_axis: { title: "Category" },
                     value_axis: { title: "Value" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:bar, charts[0][:type])
    assert_equal("Multi", charts[0][:title][:text])
    assert_equal(2, charts[0][:series].size)
    assert_equal(:bottom, charts[0][:legend][:position])
    assert_equal(true, charts[0][:data_labels][:show_value])
    assert_equal("Category", charts[0][:category_axis][:title][:text])
    assert_equal("Value", charts[0][:value_axis][:title][:text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shapes with preset geometry and text" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(preset: "ellipse", text: "Hello", name: "Oval 1",
                     from_col: 1, from_row: 2, to_col: 4, to_row: 6)
    writer.add_shape(preset: "roundRect", name: "RR 1",
                     from_col: 5, from_row: 0, to_col: 8, to_row: 3)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(2, shapes.size)
    assert_equal("ellipse", shapes[0][:preset])
    assert_equal("Hello", shapes[0][:text])
    assert_equal("Oval 1", shapes[0][:name])
    assert_equal(1, shapes[0][:from_col])
    assert_equal(2, shapes[0][:from_row])
    assert_equal("roundRect", shapes[1][:preset])
    assert_equal("RR 1", shapes[1][:name])
    assert_nil(shapes[1][:text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivot table with column_fields and items" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           column_fields: [1],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           items: { 0 => %w[A B C], 1 => %w[East West] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    assert_equal([0], pts[0][:row_fields])
    assert_equal([1], pts[0][:column_fields])
    assert_equal("axisRow", pts[0][:fields][0][:axis])
    assert_equal("axisCol", pts[0][:fields][1][:axis])
    assert_equal(true, pts[0][:fields][2][:data_field])
    # Items parsed from pivotField
    assert_equal(4, pts[0][:fields][0][:items].size) # 3 data + 1 default
    assert_equal(0, pts[0][:fields][0][:items][0][:index])
    assert_equal("default", pts[0][:fields][0][:items].last[:type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivot table extended attributes (dataCaption, dataOnRows, grandTotals, compact, outline, showHeaders)" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           data_caption: "Custom Caption",
                           data_on_rows: true,
                           row_grand_totals: false,
                           column_grand_totals: false,
                           compact: false,
                           outline: false,
                           show_headers: false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    assert_equal("Custom Caption", pts[0][:data_caption])
    assert_equal(true, pts[0][:data_on_rows])
    assert_equal(false, pts[0][:row_grand_totals])
    assert_equal(false, pts[0][:column_grand_totals])
    assert_equal(false, pts[0][:compact])
    assert_equal(false, pts[0][:outline])
    assert_equal(false, pts[0][:show_headers])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "PivotTableListener keeps the name and location when extLst holds an x14:pivotTableDefinition" do
    pivot_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable2" cacheId="3" dataCaption="Values">
        <location ref="A3:B12" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>
        <pivotFields count="2"><pivotField axis="axisRow" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>
        <rowFields count="1"><field x="0"/></rowFields>
        <dataFields count="1"><dataField name="Sum of Total" fld="1" baseField="0" baseItem="0"/></dataFields>
        <extLst>
          <ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
            <x14:pivotTableDefinition hideValuesRow="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>
          </ext>
        </extLst>
      </pivotTableDefinition>
    XML
    listener = Xlsxrb::Ooxml::Reader::PivotTableListener.new
    parser = REXML::Parsers::SAX2Parser.new(pivot_xml)
    parser.listen(listener)
    parser.parse
    pt = listener.pivot_table
    assert_equal(["PivotTable2", "A3:B12", [0]], [pt[:name], pt[:destination], pt[:row_fields]])
    assert_equal(1, pt[:data_fields].first[:field])
  end

  test "reader parses pivotField showAll, compact, outline, subtotalTop, numFmtId, sortType" do
    require "xlsxrb/ooxml/reader"
    pivot_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                            name="PivotTable1" cacheId="0" dataCaption="Values">
        <pivotFields count="2">
          <pivotField axis="axisRow" showAll="0" compact="0" outline="0" subtotalTop="0" numFmtId="164" sortType="ascending"/>
          <pivotField dataField="1" showAll="1"/>
        </pivotFields>
      </pivotTableDefinition>
    XML
    listener = Xlsxrb::Ooxml::Reader::PivotTableListener.new
    parser = REXML::Parsers::SAX2Parser.new(pivot_xml)
    parser.listen(listener)
    parser.parse
    fields = listener.pivot_table[:fields]
    assert_equal(2, fields.size)
    f0 = fields[0]
    assert_equal(false, f0[:show_all])
    assert_equal(false, f0[:compact])
    assert_equal(false, f0[:outline])
    assert_equal(false, f0[:subtotal_top])
    assert_equal(164, f0[:number_format_id])
    assert_equal("ascending", f0[:sort_type])
    f1 = fields[1]
    assert_equal(true, f1[:show_all])
  end

  test "round-trips pivotTableDefinition grandTotalCaption, errorCaption, missingCaption, tag, version attrs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    assert_equal("Grand Total", pts[0][:grand_total_caption])
    assert_equal("#N/A", pts[0][:error_caption])
    assert_equal(true, pts[0][:show_error])
    assert_equal("(blank)", pts[0][:missing_caption])
    assert_equal(false, pts[0][:show_missing])
    assert_equal("custom-tag", pts[0][:tag])
    assert_equal(2, pts[0][:indent])
    assert_equal(true, pts[0][:published])
    assert_equal(6, pts[0][:created_version])
    assert_equal(8, pts[0][:updated_version])
    assert_equal(3, pts[0][:min_refreshable_version])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableDefinition applyXxxFormats attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    assert_equal(true, pts[0][:apply_number_formats])
    assert_equal(true, pts[0][:apply_border_formats])
    assert_equal(false, pts[0][:apply_font_formats])
    assert_equal(false, pts[0][:apply_pattern_formats])
    assert_equal(false, pts[0][:apply_alignment_formats])
    assert_equal(false, pts[0][:apply_width_height_formats])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableStyleInfo" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "Sum", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           style_info: { name: "PivotStyleLight16",
                                         show_row_headers: true,
                                         show_column_headers: false,
                                         show_row_stripes: true,
                                         show_column_stripes: false,
                                         show_last_column: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    psi = pts[0][:style_info]
    assert_not_nil(psi)
    assert_equal("PivotStyleLight16", psi[:name])
    assert_equal(true, psi[:show_row_headers])
    assert_equal(false, psi[:show_column_headers])
    assert_equal(true, psi[:show_row_stripes])
    assert_equal(false, psi[:show_column_stripes])
    assert_equal(true, psi[:show_last_column])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dataField showDataAs, baseField, baseItem, numFmtId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           data_fields: [{ field: 2, name: "% of Total", subtotal: :sum,
                                           show_data_as: "percentOfTotal", base_field: 0, base_item: 0, number_format_id: 10 }],
                           field_names: %w[Category Region Amount])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    df = pts[0][:data_fields][0]
    assert_equal(:percent_of_total, df[:show_data_as])
    assert_equal(0, df[:base_field])
    assert_equal(0, df[:base_item])
    assert_equal(10, df[:number_format_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips external links" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_external_link(target: "Book2.xlsx", sheet_names: %w[Data Summary])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    els = reader.external_links
    assert_equal(1, els.size)
    assert_equal("Book2.xlsx", els[0][:target])
    assert_equal(%w[Data Summary], els[0][:sheet_names])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips external links with XML entity characters in target" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_external_link(target: "Book & 2.xlsx", sheet_names: ["Data & 1"])
    writer.add_external_link(target: "Q1 <Final> 'A'.xlsx", sheet_names: ["Sheet1"])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal(
      [
        { target: "Book & 2.xlsx", sheet_names: ["Data & 1"] },
        { target: "Q1 <Final> 'A'.xlsx", sheet_names: ["Sheet1"] }
      ],
      reader.external_links
    )
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "format_variant returns transitional for standard writer output" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal(:transitional, reader.format_variant)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "format_variant returns strict for strict namespace workbook" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    # Create a minimal XLSX with strict namespace using raw entries only.
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    # Read all entries, patch workbook.xml, then write using add_raw_entry only.
    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    entries = {}
    reader.entry_names.each do |name|
      content = reader.raw_entry(name)
      if name == "xl/workbook.xml"
        content = content.gsub(
          "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "http://purl.oclc.org/ooxml/spreadsheetml/main/2006/main"
        )
      end
      entries[name] = content
    end

    # Write patched file using ZipGenerator directly.
    gen = Xlsxrb::Ooxml::ZipGenerator.new(xlsx_path)
    entries.each { |name, data| gen.add_entry(name, data) }
    gen.generate

    reader2 = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal(:strict, reader2.format_variant)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shared string table mode" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.use_shared_strings!
    writer.set_cell("A1", "hello")
    writer.set_cell("B1", "hello")
    writer.set_cell("C1", "world")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    assert_equal("hello", cells["A1"])
    assert_equal("hello", cells["B1"])
    assert_equal("world", cells["C1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  # --- Phase 2: Reader unit tests ---

  test "round-trips images through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "img test")
    writer.insert_image(png_bytes, ext: "png", from_col: 1, from_row: 2, to_col: 6, to_row: 12,
                                   name: "RoundTrip Pic", description: "Round-trip image description")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal("RoundTrip Pic", imgs[0][:name])
    assert_equal("Round-trip image description", imgs[0][:description])
    assert_equal(1, imgs[0][:from_col])
    assert_equal(2, imgs[0][:from_row])
    assert_equal(6, imgs[0][:to_col])
    assert_equal(12, imgs[0][:to_row])
    assert_not_nil(imgs[0][:target])

    # Verify image data is accessible.
    img_data = reader.raw_entry("xl/media/image1.png")
    assert_equal(png_bytes, img_data)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image cNvPr title and hidden" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", title: "My tooltip", hidden: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal("My tooltip", imgs[0][:title])
    assert_equal(true, imgs[0][:hidden])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image macro attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", macro: "MyMacro")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal("MyMacro", imgs[0][:macro])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image picLocks attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", no_crop: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(true, imgs[0][:no_change_aspect])
    assert_equal(true, imgs[0][:no_crop])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image published (fPublished) attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", published: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(true, imgs[0][:published])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image line_color and line_width via a:ln" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", line_color: "FF0000", line_width: 25_400)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal("FF0000", imgs[0][:line_color])
    assert_equal(25_400, imgs[0][:line_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image rotation via a:xfrm rot" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", rotation: 90)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal(90, imgs[0][:rotation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image src_rect cropping" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", src_rect: { top: 10_000, bottom: 20_000, left: 5000, right: 15_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    sr = imgs[0][:src_rect]
    assert_not_nil(sr)
    assert_equal(10_000, sr[:top])
    assert_equal(20_000, sr[:bottom])
    assert_equal(5000, sr[:left])
    assert_equal(15_000, sr[:right])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image alpha_mod_fix transparency" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    png = "\x89PNG".b
    writer.insert_image(png, ext: "png", name: "Pic1", alpha_mod_fix: 50_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal(50_000, imgs[0][:alpha_mod_fix])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips charts through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Value")
    writer.add_chart(type: :bar, title: "My Chart")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:bar, charts[0][:type])
    assert_equal("My Chart", charts[0][:title][:text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image editAs attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", edit_as: "absolute")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal("absolute", imgs[0][:edit_as])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape editAs attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Hello", edit_as: "absolute")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("absolute", shapes[0][:edit_as])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape description attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Hello", description: "A rectangle shape")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("A rectangle shape", shapes[0][:description])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape macro and textlink attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Click me", macro: "ShapeMacro", textlink: "$A$1")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("ShapeMacro", shapes[0][:macro])
    assert_equal("$A$1", shapes[0][:textlink])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape f_locks_text attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Locked", f_locks_text: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:f_locks_text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape no_grp and no_rot lock attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", no_grp: true, no_rot: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:no_grp])
    assert_equal(true, shapes[0][:no_rot])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape fill_color via solidFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", fill_color: "00FF00")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("00FF00", shapes[0][:fill_color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape fill_alpha and line_alpha" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", fill_color: "FF0000", fill_alpha: 50_000,
                     line_color: "0000FF", line_alpha: 75_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("FF0000", shapes[0][:fill_color])
    assert_equal(50_000, shapes[0][:fill_alpha])
    assert_equal("0000FF", shapes[0][:line_color])
    assert_equal(75_000, shapes[0][:line_alpha])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape fill_color_transforms" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_shape(preset: "rect", fill_color: "FF0000",
                     fill_color_transforms: [{ type: "tint", val: 50_000 }, { type: "shade", val: 80_000 }],
                     line_color: "0000FF",
                     line_color_transforms: [{ type: "lumMod", val: 60_000 }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    ft = shapes[0][:fill_color_transforms]
    assert_equal(2, ft.size)
    assert_equal("tint", ft[0][:type])
    assert_equal(50_000, ft[0][:val])
    assert_equal("shade", ft[1][:type])
    assert_equal(80_000, ft[1][:val])
    lt = shapes[0][:line_color_transforms]
    assert_equal(1, lt.size)
    assert_equal("lumMod", lt[0][:type])
    assert_equal(60_000, lt[0][:val])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_color and line_width via a:ln" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", line_color: "0000FF", line_width: 12_700)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("0000FF", shapes[0][:line_color])
    assert_equal(12_700, shapes[0][:line_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape bodyPr attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Hello", text_wrap: "square", text_anchor: "ctr", text_vert_overflow: "clip")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("square", shapes[0][:text_wrap])
    assert_equal("ctr", shapes[0][:text_anchor])
    assert_equal("clip", shapes[0][:text_vert_overflow])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape rotation via a:xfrm rot" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", rotation: 90)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(90, shapes[0][:rotation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape no_fill and no_line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", no_fill: true, no_line: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:no_fill])
    assert_equal(true, shapes[0][:no_line])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape adjust values" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "roundRect",
                     adjust_values: [{ name: "adj", fmla: "val 16667" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("roundRect", shapes[0][:preset])
    assert_equal(1, shapes[0][:adjust_values].size)
    assert_equal("adj", shapes[0][:adjust_values][0][:name])
    assert_equal("val 16667", shapes[0][:adjust_values][0][:fmla])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text font properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Styled",
                     text_font: { bold: true, italic: true, size: 1400, color: "0000FF", name: "Calibri" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:bold])
    assert_equal(true, tf[:italic])
    assert_equal(1400, tf[:size])
    assert_equal("0000FF", tf[:color])
    assert_equal("Calibri", tf[:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape autofit mode" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "None", autofit: "none")
    writer.add_shape(preset: "rect", text: "Shape", autofit: "shape")
    writer.add_shape(preset: "rect", text: "Normal", autofit: "normal")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(3, shapes.size)
    assert_equal("none", shapes[0][:autofit])
    assert_equal("shape", shapes[1][:autofit])
    assert_equal("normal", shapes[2][:autofit])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape normAutofit with fontScale and lnSpcReduction" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Scaled",
                     autofit: { type: "normal", font_scale: 90_000, ln_spc_reduction: 20_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    af = shapes[0][:autofit]
    assert_equal("normal", af[:type])
    assert_equal(90_000, af[:font_scale])
    assert_equal(20_000, af[:ln_spc_reduction])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape outer shadow" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Shadow",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "FF0000", algn: "tl" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    os = shapes[0][:outer_shadow]
    assert_not_nil(os)
    assert_equal(50_800, os[:blur_rad])
    assert_equal(38_100, os[:dist])
    assert_equal(2_700_000, os[:dir])
    assert_equal("FF0000", os[:color])
    assert_equal("tl", os[:algn])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape shadow alpha" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Shadow",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000", alpha: 50_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    os = shapes[0][:outer_shadow]
    assert_equal("000000", os[:color])
    assert_equal(50_000, os[:alpha])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape gradient fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Grad",
                     gradient_fill: { stops: [{ pos: 0, color: "FF0000" }, { pos: 100_000, color: "0000FF" }], angle: 5_400_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    gf = shapes[0][:gradient_fill]
    assert_not_nil(gf)
    assert_equal(2, gf[:stops].size)
    assert_equal(0, gf[:stops][0][:pos])
    assert_equal("FF0000", gf[:stops][0][:color])
    assert_equal(100_000, gf[:stops][1][:pos])
    assert_equal("0000FF", gf[:stops][1][:color])
    assert_equal(5_400_000, gf[:angle])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape gradient_fill path with rot_with_shape" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "RadGrad",
                     gradient_fill: { stops: [{ pos: 0, color: "FFFFFF" }, { pos: 100_000, color: "000000" }],
                                      path: "circle", rot_with_shape: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    gf = shapes[0][:gradient_fill]
    assert_not_nil(gf)
    assert_equal("circle", gf[:path])
    assert_equal(true, gf[:rot_with_shape])
    assert_equal(2, gf[:stops].size)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape pattern_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Patt",
                     pattern_fill: { preset: "ltDnDiag", foreground_color: "FF0000", background_color: "FFFFFF" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    pf = shapes[0][:pattern_fill]
    assert_not_nil(pf)
    assert_equal("ltDnDiag", pf[:preset])
    assert_equal("FF0000", pf[:foreground_color])
    assert_equal("FFFFFF", pf[:background_color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line dash style" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Dashed", line_color: "FF0000", line_dash: "lgDash")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("lgDash", shapes[0][:line_dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_custom_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "CustDash",
                     line_color: "000000",
                     line_custom_dash: [{ d: 300_000, sp: 100_000 }, { d: 100_000, sp: 100_000 }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    cd = shapes[0][:line_custom_dash]
    assert_not_nil(cd)
    assert_equal(2, cd.size)
    assert_equal(300_000, cd[0][:d])
    assert_equal(100_000, cd[0][:sp])
    assert_equal(100_000, cd[1][:d])
    assert_equal(100_000, cd[1][:sp])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line end arrows" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Arrow", line_color: "000000",
                     head_end: { type: "triangle", w: "med", len: "med" },
                     tail_end: { type: "stealth", w: "lg", len: "lg" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("triangle", shapes[0][:head_end][:type])
    assert_equal("med", shapes[0][:head_end][:w])
    assert_equal("stealth", shapes[0][:tail_end][:type])
    assert_equal("lg", shapes[0][:tail_end][:w])
    assert_equal("lg", shapes[0][:tail_end][:len])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_cap" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Cap", line_color: "000000", line_cap: "rnd")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("rnd", shapes[0][:line_cap])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_align" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Align", line_color: "000000", line_align: "in")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("in", shapes[0][:line_align])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_compound" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Cmpd", line_color: "000000", line_compound: "dbl")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("dbl", shapes[0][:line_compound])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_join" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Join", line_color: "000000", line_join: "bevel")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("bevel", shapes[0][:line_join])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape line_miter_limit" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "ML", line_color: "000000", line_join: "miter", line_miter_limit: 800_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("miter", shapes[0][:line_join])
    assert_equal(800_000, shapes[0][:line_miter_limit])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart editAs attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_chart(type: :bar, title: "Chart1", edit_as: "oneCell")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:one_cell, charts[0][:edit_as])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart anchor positions" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(2, charts[0][:from_col])
    assert_equal(3, charts[0][:from_row])
    assert_equal(8, charts[0][:to_col])
    assert_equal(18, charts[0][:to_row])
    assert_equal(100, charts[0][:from_col_off])
    assert_equal(200, charts[0][:from_row_off])
    assert_equal(300, charts[0][:to_col_off])
    assert_equal(400, charts[0][:to_row_off])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart name and description" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     name: "Chart 1",
                     description: "A sales chart")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("Chart 1", charts[0][:name])
    assert_equal("A sales chart", charts[0][:description])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart frame_macro attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     frame_macro: "ChartMacro")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("ChartMacro", charts[0][:frame_macro])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart frame_no_group attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Sales",
                     frame_no_group: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(true, charts[0][:frame_no_group])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image clientData fLocksWithSheet and fPrintsWithSheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1", locks_with_sheet: false, prints_with_sheet: false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal(false, imgs[0][:locks_with_sheet])
    assert_equal(false, imgs[0][:prints_with_sheet])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips image anchor offsets" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    png_bytes = [
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
      0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82
    ].pack("C*")

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.insert_image(png_bytes, ext: "png", name: "Pic1",
                                   from_col: 1, from_row: 2, to_col: 5, to_row: 8,
                                   from_col_off: 100_000, from_row_off: 200_000,
                                   to_col_off: 300_000, to_row_off: 400_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    assert_equal(100_000, imgs[0][:from_colOff])
    assert_equal(200_000, imgs[0][:from_rowOff])
    assert_equal(300_000, imgs[0][:to_colOff])
    assert_equal(400_000, imgs[0][:to_rowOff])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips comments through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_cell("B1", "no note")
    writer.set_cell("B2", "world")
    writer.add_comment("A1", "Test note", author: "Me")
    writer.add_comment("B2", "Second note", author: "You")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    comments = reader.comments
    assert_equal(2, comments.size)
    assert_equal("A1", comments[0][:ref])
    assert_equal("Me", comments[0][:author])
    assert_equal("Test note", comments[0][:text])
    assert_equal("B2", comments[1][:ref])
    assert_equal("You", comments[1][:author])
    assert_equal("Second note", comments[1][:text])

    # Also verify via Xlsxrb.read (StreamSheet and loaded Elements::Worksheet)
    Xlsxrb.read(xlsx_path) do |sheet|
      assert_equal(2, sheet.comments.size)
      assert_equal("Test note", sheet.comment("A1").text)
      assert_equal("Second note", sheet.comment("B2").text)
      assert_nil(sheet.comment("C3"))

      doc = sheet.load
      assert_equal(2, doc.comments.size)
      assert_equal("Test note", doc.comment("A1").text)
      assert_true(doc["A1"].comment?)
      assert_equal("Test note", doc["A1"].comment_text)
      assert_equal("Me", doc["A1"].comment.author)
      assert_true(doc["B2"].comment?)
      assert_equal("Second note", doc["B2"].comment_text)
      assert_false(doc["B1"].comment?)
    end
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips rich text comments" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "data")
    rt = Xlsxrb.rich_text(
      { text: "Bold", font: { bold: true, size: 9, name: "Calibri" } },
      { text: " normal" }
    )
    writer.add_comment("A1", rt, author: "Tester")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    comments = reader.comments
    assert_equal(1, comments.size)
    c = comments[0]
    assert_equal("A1", c[:ref])
    assert_equal("Tester", c[:author])
    assert_instance_of(Xlsxrb::Elements::RichText, c[:text])
    assert_equal("Bold normal", c[:text].to_s)
    runs = c[:text].runs
    assert_equal(2, runs.size)
    assert_equal("Bold", runs[0].text)
    assert_true(runs[0].font.bold?)
    assert_equal(9.0, runs[0].font.size)
    assert_equal("Calibri", runs[0].font.name)
    assert_equal(" normal", runs[1].text)
    assert_nil(runs[1].font)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "entry_names lists all ZIP entries" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    names = reader.entry_names
    assert(names.include?("[Content_Types].xml"))
    assert(names.include?("xl/workbook.xml"))
    assert(names.include?("xl/worksheets/sheet1.xml"))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "macros? returns false for normal xlsx" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_false(reader.macros?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "copy_entries_from preserves all content" do
    source_tempfile = Tempfile.new(["xlsxrb-src", ".xlsx"])
    source_path = source_tempfile.path
    source_tempfile.close

    output_tempfile = Tempfile.new(["xlsxrb-out", ".xlsx"])
    output_path = output_tempfile.path
    output_tempfile.close

    # Write source with images and comments.
    png_bytes = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
                 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
                 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
                 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
                 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
                 0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
                 0x00, 0x00, 0x02, 0x00, 0x01, 0xE2, 0x21, 0xBC,
                 0x33, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
                 0x44, 0xAE, 0x42, 0x60, 0x82].pack("C*")
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "original")
    writer.insert_image(png_bytes, ext: "png")
    writer.add_comment("A1", "Original comment", author: "Author")
    writer.write(source_path)

    # Copy entries through another Writer.
    writer2 = Xlsxrb::Ooxml::Writer.new
    writer2.copy_entries_from(source_path)
    writer2.write(output_path)

    # Verify output has images and comments.
    reader = Xlsxrb::Ooxml::Reader.new(output_path)
    imgs = reader.images
    assert_equal(1, imgs.size)
    comments = reader.comments
    assert_equal(1, comments.size)
    assert_equal("Original comment", comments[0][:text])
  ensure
    File.delete(source_path) if source_path && File.exist?(source_path)
    File.delete(output_path) if output_path && File.exist?(output_path)
  end

  test "round-trips sheet protection through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_protection(password: "CF1A", allow_objects: false, allow_scenarios: false)
    writer.set_cell("A1", "Protected")

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    prot = reader.sheet_protection
    assert_not_nil(prot)
    assert_equal(true, prot[:sheet])
    assert_equal("CF1A", prot[:legacy_password_hash])
    assert_equal(false, prot[:allow_objects])
    assert_equal(false, prot[:allow_scenarios])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips all 15 sheet protection allow_* flags with ECMA-376 defaults" do
    io_all = StringIO.new
    Xlsxrb.write(io_all) do |w|
      w.sheet("AllSet") do |s|
        s.sheet_protection(
          sheet: true,
          allow_objects: false, allow_scenarios: false,
          allow_select_locked_cells: false, allow_select_unlocked_cells: false,
          allow_format_cells: true, allow_format_columns: true, allow_format_rows: true,
          allow_insert_columns: true, allow_insert_rows: true, allow_insert_hyperlinks: true,
          allow_delete_columns: true, allow_delete_rows: true,
          allow_sort: true, allow_auto_filter: true, allow_pivot_tables: true
        )
        s.row([1])
      end
      w.sheet("DefaultsOnly") do |s|
        s.sheet_protection(sheet: true)
        s.row([2])
      end
    end

    wb = Xlsxrb.load(StringIO.new(io_all.string))
    sp_all = wb.sheet("AllSet").sheet_protection
    assert_true(sp_all.sheet?)
    assert_false(sp_all.allow_objects?)
    assert_false(sp_all.allow_scenarios?)
    assert_false(sp_all.allow_select_locked_cells?)
    assert_false(sp_all.allow_select_unlocked_cells?)
    assert_true(sp_all.allow_format_cells?)
    assert_true(sp_all.allow_format_columns?)
    assert_true(sp_all.allow_format_rows?)
    assert_true(sp_all.allow_insert_columns?)
    assert_true(sp_all.allow_insert_rows?)
    assert_true(sp_all.allow_insert_hyperlinks?)
    assert_true(sp_all.allow_delete_columns?)
    assert_true(sp_all.allow_delete_rows?)
    assert_true(sp_all.allow_sort?)
    assert_true(sp_all.allow_auto_filter?)
    assert_true(sp_all.allow_pivot_tables?)

    sp_def = wb.sheet("DefaultsOnly").sheet_protection
    assert_true(sp_def.sheet?)
    assert_true(sp_def.allow_objects?)
    assert_true(sp_def.allow_scenarios?)
    assert_true(sp_def.allow_select_locked_cells?)
    assert_true(sp_def.allow_select_unlocked_cells?)
    assert_false(sp_def.allow_format_cells?)
    assert_false(sp_def.allow_format_columns?)
    assert_false(sp_def.allow_format_rows?)
    assert_false(sp_def.allow_insert_columns?)
    assert_false(sp_def.allow_insert_rows?)
    assert_false(sp_def.allow_insert_hyperlinks?)
    assert_false(sp_def.allow_delete_columns?)
    assert_false(sp_def.allow_delete_rows?)
    assert_false(sp_def.allow_sort?)
    assert_false(sp_def.allow_auto_filter?)
    assert_false(sp_def.allow_pivot_tables?)
  end

  test "round-trips workbook protection through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_protection(lock_structure: true)
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    prot = reader.workbook_protection
    assert_not_nil(prot)
    assert_equal(true, prot[:lock_structure])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook protection lockRevision and revision algorithm attrs" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_workbook_protection(
      lock_structure: true,
      lock_revision: true,
      revisions_algorithm_name: "SHA-512",
      revisions_hash_value: "abc123",
      revisions_salt_value: "salt456",
      revisions_spin_count: 100_000
    )
    writer.set_cell("A1", "test")

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    prot = reader.workbook_protection
    assert_not_nil(prot)
    assert_equal(true, prot[:lock_structure])
    assert_equal(true, prot[:lock_revision])
    assert_equal("SHA-512", prot[:revisions_algorithm_name])
    assert_equal("abc123", prot[:revisions_hash_value])
    assert_equal("salt456", prot[:revisions_salt_value])
    assert_equal(100_000, prot[:revisions_spin_count])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips rich text inline through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    rt = Xlsxrb.rich_text(
      { text: "Bold", font: { bold: true, size: 14.0, color: "FFFF0000" } },
      { text: " Normal" }
    )
    writer.set_cell("A1", rt)

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    result = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::RichText, result)
    assert_equal(2, result.runs.size)
    assert_equal("Bold", result.runs[0].text)
    assert_true(result.runs[0].font.bold?)
    assert_equal(14.0, result.runs[0].font.size)
    assert_equal(" Normal", result.runs[1].text)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips rich text through shared strings" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.use_shared_strings!
    rt = Xlsxrb.rich_text(
      { text: "Italic", font: { italic: true } },
      { text: " plain" }
    )
    writer.set_cell("A1", rt)

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    result = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::RichText, result)
    assert_equal(2, result.runs.size)
    assert_equal("Italic", result.runs[0].text)
    assert_true(result.runs[0].font.italic?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shared formulas through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.set_cell("B1", Xlsxrb::Elements::Formula.new(expression: "A1*2", type: :shared, ref: "B1:B2", shared_index: 0, cached_value: "20"))
    writer.set_cell("B2", Xlsxrb::Elements::Formula.new(expression: "", type: :shared, shared_index: 0, cached_value: "40"))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    b1 = cells["B1"]
    assert_instance_of(Xlsxrb::Elements::Formula, b1)
    assert_equal(:shared, b1.type)
    assert_equal("B1:B2", b1.ref)
    assert_equal(0, b1.shared_index)
    assert_equal("A1*2", b1.expression)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips array formulas through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.set_cell("B1", 3)
    writer.set_cell("B2", 4)
    writer.set_cell("C1", Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A2*B1:B2)", type: :array, ref: "C1", cached_value: "11"))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    c1 = cells["C1"]
    assert_instance_of(Xlsxrb::Elements::Formula, c1)
    assert_equal(:array, c1.type)
    assert_equal("C1", c1.ref)
    assert_equal("SUM(A1:A2*B1:B2)", c1.expression)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "Xlsxrb.load, Xlsxrb.read, and to_data preserve shared and array formula attributes and expand shared slaves" do
    xlsx_bytes = Tempfile.create(["xlsxrb-load-formulas", ".xlsx"]) do |tmp|
      tmp.close
      writer = Xlsxrb::Ooxml::Writer.new
      writer.set_cell("A1", 10)
      writer.set_cell("A2", 20)
      writer.set_cell("A3", 30)
      writer.set_cell("B1", Xlsxrb::Elements::Formula.new(expression: "A1*2", type: :shared, ref: "B1:B3", shared_index: 0, cached_value: 20))
      writer.set_cell("B2", Xlsxrb::Elements::Formula.new(expression: "", type: :shared, shared_index: 0, cached_value: 40))
      writer.set_cell("B3", Xlsxrb::Elements::Formula.new(expression: "", type: :shared, shared_index: 0, cached_value: 60))
      writer.set_cell("C1", Xlsxrb::Elements::Formula.new(expression: "SUM(A1:A3)", type: :array, ref: "C1", cached_value: 60))
      writer.write(tmp.path)
      File.binread(tmp.path)
    end

    loaded = Xlsxrb.load(StringIO.new(xlsx_bytes))
    sheet = loaded.sheet(0)
    assert_equal(:shared, sheet["B1"].formula.type)
    assert_equal("B1:B3", sheet["B1"].formula.ref)
    assert_equal(0, sheet["B1"].formula.shared_index)
    assert_equal("A1*2", sheet["B1"].formula_expression)
    assert_equal(:shared, sheet["B2"].formula.type)
    assert_equal(0, sheet["B2"].formula.shared_index)
    assert_equal("A2*2", sheet["B2"].formula_expression)
    assert_equal("A3*2", sheet["B3"].formula_expression)
    assert_equal(:array, sheet["C1"].formula.type)
    assert_equal("C1", sheet["C1"].formula.ref)
    assert_equal("SUM(A1:A3)", sheet["C1"].formula_expression)

    # Skipping row 0 in Xlsxrb.read must still expand shared slave formulas in rows 1 and 2.
    streamed = {}
    Xlsxrb.read(StringIO.new(xlsx_bytes)) do |ss|
      ss.each_row do |row|
        next if row.index.zero?

        streamed[row.index] = row["B"].formula_expression
      end
    end
    assert_equal({ 1 => "A2*2", 2 => "A3*2" }, streamed)

    resaved = Xlsxrb.write(loaded)
    resaved_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(resaved)).read_entry("xl/worksheets/sheet1.xml")
    assert_include(resaved_xml, '<f t="shared" si="0" ref="B1:B3">A1*2</f>')
    assert_include(resaved_xml, '<f t="shared" si="0"/>')

    reloaded = Xlsxrb.load(StringIO.new(resaved)).sheet(0)
    assert_equal("A1*2", reloaded["B1"].formula_expression)
    assert_equal("A2*2", reloaded["B2"].formula_expression)
    assert_equal("A3*2", reloaded["B3"].formula_expression)
    assert_equal(:array, reloaded["C1"].formula.type)
    assert_equal("SUM(A1:A3)", reloaded["C1"].formula_expression)
  end

  test "round-trips formula calculate_always through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "NOW()", cached_value: "45000", calculate_always: true))
    writer.set_cell("B1", Xlsxrb::Elements::Formula.new(expression: "A1+1", cached_value: "2"))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    a1 = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::Formula, a1)
    assert_true(a1.calculate_always?)
    assert_equal("NOW()", a1.expression)

    b1 = cells["B1"]
    assert_instance_of(Xlsxrb::Elements::Formula, b1)
    assert_false(b1.calculate_always?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips formula aca attribute through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B10)", type: :array, ref: "A1", always_calculate_array: true))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    a1 = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::Formula, a1)
    assert_equal(true, a1.always_calculate_array?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips formula bx attribute through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(expression: "SUM(B1:B10)", assign_to_name: true))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    a1 = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::Formula, a1)
    assert_equal(true, a1.assign_to_name?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips formula dataTable type with dt2d dtr r1 r2" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", Xlsxrb::Elements::Formula.new(
                            expression: "", type: :data_table,
                            data_table_2d: true, data_table_row: true, data_table_ref1: "A$1", data_table_ref2: "$A1"
                          ))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells
    a1 = cells["A1"]
    assert_instance_of(Xlsxrb::Elements::Formula, a1)
    assert_equal(:data_table, a1.type)
    assert_equal(true, a1.data_table_2d?)
    assert_equal(true, a1.data_table_row?)
    assert_equal("A$1", a1.data_table_ref1)
    assert_equal("$A1", a1.data_table_ref2)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips calcChain through writer and reader" do
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("B1", Xlsxrb::Elements::Formula.new(expression: "A1*2", cached_value: "20"))

    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chain = reader.calc_chain
    assert_equal(1, chain.size)
    assert_equal("B1", chain[0][:ref])
    assert_equal(1, chain[0][:sheet_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell phonetic attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_cell_phonetic("A1")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ph = reader.cell_phonetic
    assert_equal(true, ph["A1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell alignment attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(
      alignment: { horizontal: "center", vertical: "top", wrap_text: true,
                   text_rotation: 45, indent: 2, shrink_to_fit: true }
    )
    writer.set_cell("A1", "aligned")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    alignment = cs["A1"][:alignment]
    assert_not_nil(alignment, "alignment should be present")
    assert_equal("center", alignment[:horizontal])
    assert_equal("top", alignment[:vertical])
    assert_equal(true, alignment[:wrap_text])
    assert_equal(45, alignment[:text_rotation])
    assert_equal(2, alignment[:indent])
    assert_equal(true, alignment[:shrink_to_fit])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "Xlsxrb.load keeps the relative indent, the reading order, and the last-line justification of an alignment" do
    alignment = Xlsxrb::Elements::Alignment.new(horizontal: :distributed, relative_indent: -2, reading_order: 2, justify_last_line: true)
    built = Xlsxrb::Elements::Workbook.new(
      sheets: [Xlsxrb::Elements::Worksheet.new(name: "S")],
      styles: { cell_formats: [{ number_format_id: 0 }, { number_format_id: 0, alignment: alignment.to_h }], differential_formats: [{ alignment: alignment.to_h }] }
    )
    written = Xlsxrb.write(built)
    loaded = Xlsxrb.load(StringIO.new(written))

    assert_equal(alignment, loaded.styles.cell_formats.last.alignment)
    assert_nil(loaded.styles.cell_formats.first.alignment)
    assert_equal(alignment, loaded.styles.differential_formats.first.alignment)
    assert_equal(loaded, Xlsxrb.load(StringIO.new(Xlsxrb.write(loaded))))

    styles_xml = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(written)) { |zip| zip.read_entry("xl/styles.xml") }
    off = styles_xml.sub('readingOrder="2" justifyLastLine="1"', 'readingOrder="0" justifyLastLine="0"')
    refute_equal(styles_xml, off)
    read = Xlsxrb::Ooxml::StylesParser.parse(off).cell_formats.last.alignment
    assert_equal([0, false, -2], [read.reading_order, read.justify_last_line?, read.relative_indent])
  end

  test "round-trips extended font attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(
      bold: true, italic: true, strike: true, size: 12, name: "Calibri",
      color: "FF0000FF", underline: "double", vertical_align: "superscript",
      scheme: "minor", family: 2
    )
    style_id = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "extended")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    font = cs["A1"][:font]
    assert_not_nil(font, "font should be present")
    assert_equal(true, font[:bold])
    assert_equal(true, font[:italic])
    assert_equal(true, font[:strike])
    assert_equal("double", font[:underline])
    assert_equal("superscript", font[:vertical_align])
    assert_equal("minor", font[:scheme])
    assert_equal(2, font[:family])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips gradient fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(
      gradient: { type: "linear", degree: 90,
                  stops: [{ position: 0, color: "FFFF0000" }, { position: 1, color: "FF0000FF" }] }
    )
    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "gradient")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    fill = cs["A1"][:fill]
    assert_not_nil(fill, "fill should be present")
    gradient = fill[:gradient]
    assert_not_nil(gradient, "gradient should be present")
    assert_equal(:linear, gradient[:type])
    assert_equal(90.0, gradient[:degree])
    assert_equal(2, gradient[:stops].size)
    assert_equal(0.0, gradient[:stops][0][:position])
    assert_equal("FFFF0000", gradient[:stops][0][:color])
    assert_equal(1.0, gradient[:stops][1][:position])
    assert_equal("FF0000FF", gradient[:stops][1][:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips diagonal border" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      left: { style: "thin" }, diagonal: { style: "thin", color: "FFFF0000" },
      diagonal_up: true, diagonal_down: true
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "diag")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    border = cs["A1"][:border]
    assert_not_nil(border, "border should be present")
    assert_equal(true, border[:diagonal_up])
    assert_equal(true, border[:diagonal_down])
    assert_equal("thin", border[:diagonal][:style])
    assert_equal("FFFF0000", border[:diagonal][:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell protection attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(protection: { locked: false, hidden: true })
    writer.set_cell("A1", "protected")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    prot = cs["A1"][:protection]
    assert_not_nil(prot, "protection should be present")
    assert_equal(false, prot[:locked])
    assert_equal(true, prot[:hidden])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips font theme and indexed colors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid1 = writer.add_font(size: 11, name: "Calibri", theme: 1, tint: -0.25)
    fid2 = writer.add_font(size: 11, name: "Calibri", indexed: 10)
    s1 = writer.add_cell_style(font_id: fid1)
    s2 = writer.add_cell_style(font_id: fid2)
    writer.set_cell("A1", "theme")
    writer.set_cell_style("A1", s1)
    writer.set_cell("A2", "indexed")
    writer.set_cell_style("A2", s2)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    assert_equal(1, cs["A1"][:font][:theme])
    assert_in_delta(-0.25, cs["A1"][:font][:tint], 0.001)
    assert(cs.key?("A2"), "A2 should have a style")
    assert_equal(10, cs["A2"][:font][:indexed])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fill theme colors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(pattern_type: "solid", foreground_color_theme: 4, foreground_color_tint: 0.6)
    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "theme fill")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    fill = cs["A1"][:fill]
    assert_not_nil(fill, "fill should be present")
    assert_equal(4, fill[:foreground_color_theme])
    assert_in_delta(0.6, fill[:foreground_color_tint], 0.001)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fill auto colors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fill_id = writer.add_fill(pattern_type: "solid", foreground_color_auto: true, background_color_auto: true)
    style_id = writer.add_cell_style(fill_id: fill_id)
    writer.set_cell("A1", "auto fill")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    fill = cs["A1"][:fill]
    assert_not_nil(fill, "fill should be present")
    assert_equal(true, fill[:foreground_color_auto])
    assert_equal(true, fill[:background_color_auto])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips border theme color and tabColor theme" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(left: { style: "thin", theme: 1, tint: -0.25 })
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "themed border")
    writer.set_cell_style("A1", style_id)
    writer.set_sheet_property(:tab_color_theme, 3)
    writer.set_sheet_property(:tab_color_tint, -0.5)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    border = cs["A1"][:border]
    assert_equal(1, border[:left][:theme])
    assert_in_delta(-0.25, border[:left][:tint], 0.001)

    props = reader.sheet_properties
    assert_equal(3, props[:tab_color_theme])
    assert_in_delta(-0.5, props[:tab_color_tint], 0.001)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips expanded conditional formatting rule types" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_dxf(font: { bold: true, color: "FFFF0000" })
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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(6, cfs.size)

    # aboveAverage (below average + equal)
    assert_equal("aboveAverage", cfs[0][:type])
    assert_equal(false, cfs[0][:above_average])
    assert_equal(true, cfs[0][:equal_average])

    # top10 (bottom 5 percent)
    assert_equal("top10", cfs[1][:type])
    assert_equal(5, cfs[1][:rank])
    assert_equal(true, cfs[1][:percent])
    assert_equal(true, cfs[1][:bottom])

    # duplicateValues
    assert_equal("duplicateValues", cfs[2][:type])

    # containsText
    assert_equal("containsText", cfs[3][:type])
    assert_equal("hello", cfs[3][:text])
    assert_equal(1, cfs[3][:formulas].size)

    # beginsWith
    assert_equal("beginsWith", cfs[4][:type])
    assert_equal("foo", cfs[4][:text])

    # endsWith
    assert_equal("endsWith", cfs[5][:type])
    assert_equal("bar", cfs[5][:text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips rich text with extended font attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    rt = Xlsxrb.rich_text(
      { text: "Strike", font: { strike: true, name: "Arial", size: 11 } },
      { text: "DblUnder", font: { underline: :double, name: "Arial", size: 11 } },
      { text: "Super", font: { vertical_align: :superscript, name: "Arial", size: 11 } },
      { text: "Theme", font: { color: { theme: 1, tint: 0.5 }, name: "Calibri", size: 11, family: 2, scheme: :minor } },
      { text: "Indexed", font: { color: { indexed: 10 }, name: "Calibri", size: 11 } }
    )
    writer.set_cell("A1", rt)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    val = reader.cells["A1"]
    assert_instance_of(Xlsxrb::Elements::RichText, val)
    runs = val.runs

    assert_equal(5, runs.size)

    # Run 0: strike
    assert_equal("Strike", runs[0].text)
    assert_true(runs[0].font.strike?)

    # Run 1: double underline
    assert_equal("DblUnder", runs[1].text)
    assert_equal(:double, runs[1].font.underline)

    # Run 2: superscript
    assert_equal("Super", runs[2].text)
    assert_equal(:superscript, runs[2].font.vertical_align)

    # Run 3: theme color, family, scheme
    assert_equal("Theme", runs[3].text)
    assert_equal(1, runs[3].font.color.theme)
    assert_in_delta(0.5, runs[3].font.color.tint, 0.001)
    assert_equal(2, runs[3].font.family)
    assert_equal(:minor, runs[3].font.scheme)

    # Run 4: indexed color
    assert_equal("Indexed", runs[4].text)
    assert_equal(10, runs[4].font.color.indexed)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips CF colorScale and dataBar with theme/indexed colors" do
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

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(2, cfs.size)

    cs_colors = cfs[0][:color_scale][:colors]
    assert_equal(2, cs_colors.size)
    assert_equal(4, cs_colors[0].theme)
    assert_in_delta(-0.25, cs_colors[0].tint, 0.001)
    assert_equal(9, cs_colors[1].theme)

    db_color = cfs[1][:data_bar][:color]
    assert_equal(10, db_color.indexed)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips gradient fill with theme/indexed stop colors" do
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

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    gradient = cs["A1"][:fill][:gradient]
    assert_not_nil(gradient, "gradient should be present")
    stops = gradient[:stops]
    assert_equal(2, stops.size)
    assert_equal(4, stops[0][:theme])
    assert_in_delta(-0.5, stops[0][:tint], 0.001)
    assert_equal(12, stops[1][:indexed])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips complete set of CF rule types" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.add_dxf(font: { bold: true, color: "FFFF0000" })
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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(6, cfs.size)

    # expression
    assert_equal("expression", cfs[0][:type])
    assert_equal(["MOD(ROW(),2)=0"], cfs[0][:formulas])

    # uniqueValues
    assert_equal("uniqueValues", cfs[1][:type])

    # notContainsText
    assert_equal("notContainsText", cfs[2][:type])
    assert_equal("bad", cfs[2][:text])

    # containsBlanks
    assert_equal("containsBlanks", cfs[3][:type])

    # notContainsBlanks
    assert_equal("notContainsBlanks", cfs[4][:type])

    # timePeriod
    assert_equal("timePeriod", cfs[5][:type])
    assert_equal("lastWeek", cfs[5][:time_period])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips DXF with alignment, protection, and numFmt" do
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

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    differential_formats = reader.differential_formats
    assert_equal(1, differential_formats.size)
    dxf = differential_formats[0]

    assert_equal(true, dxf[:font][:bold])
    assert_equal(164, dxf[:number_format][:number_format_id])
    assert_equal("#,##0.00", dxf[:number_format][:format_code])
    assert_equal("center", dxf[:alignment][:horizontal])
    assert_equal(true, dxf[:alignment][:wrap_text])
    assert_equal(false, dxf[:protection][:locked])
    assert_equal(true, dxf[:protection][:hidden])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips error cell values through writer and reader" do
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

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells

    %w[A1 B1 C1 D1 E1 F1 G1].each do |ref|
      assert_instance_of(Xlsxrb::Elements::CellError, cells[ref], "Expected CellError for #{ref}")
    end

    assert_equal("#N/A", cells["A1"].code)
    assert_equal("#DIV/0!", cells["B1"].code)
    assert_equal("#VALUE!", cells["C1"].code)
    assert_equal("#REF!", cells["D1"].code)
    assert_equal("#NAME?", cells["E1"].code)
    assert_equal("#NUM!", cells["F1"].code)
    assert_equal("#NULL!", cells["G1"].code)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips extended core properties through writer and reader" do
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

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.core_properties

    assert_equal("My Title", props[:title])
    assert_equal("My Subject", props[:subject])
    assert_equal("Alice", props[:creator])
    assert_equal("ruby, xlsx", props[:keywords])
    assert_equal("A test document", props[:description])
    assert_equal("Bob", props[:last_modified_by])
    assert_equal("3", props[:revision])
    assert_equal("Reports", props[:category])
    assert_equal("Draft", props[:content_status])
    assert_equal("en-US", props[:language])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips split pane through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_split_pane(x_split: 120, y_split: 90, top_left_cell: "C4")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pane = reader.freeze_pane

    assert_equal(:split, pane[:state])
    assert_equal(120, pane[:x_split])
    assert_equal(90, pane[:y_split])
    assert_equal("C4", pane[:top_left_cell])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips colorFilter and iconFilter through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "H1")
    writer.set_cell("B1", "H2")
    writer.set_auto_filter("A1:B10")
    writer.add_filter_column(0, { type: :color_filter, differential_format_id: 0, cell_color: false })
    writer.add_filter_column(1, { type: :icon_filter, icon_set: "3Arrows", icon_id: 2 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    filters = reader.filter_columns

    cf = filters[0]
    assert_equal(:color_filter, cf[:type])
    assert_equal(0, cf[:differential_format_id])
    assert_equal(false, cf[:cell_color])

    icf = filters[1]
    assert_equal(:icon_filter, icf[:type])
    assert_equal("3Arrows", icf[:icon_set])
    assert_equal(2, icf[:icon_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips Time values as fractional serial through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    t = Time.utc(2024, 3, 15, 14, 30, 0)
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", t)
    writer.set_cell("B1", Date.new(2024, 1, 1))
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cells = reader.cells

    # Time cell should be returned as Time
    assert_instance_of(Time, cells["A1"])
    assert_equal(2024, cells["A1"].year)
    assert_equal(3, cells["A1"].month)
    assert_equal(15, cells["A1"].day)
    assert_equal(14, cells["A1"].hour)
    assert_equal(30, cells["A1"].min)
    assert_equal(0, cells["A1"].sec)

    # Date cell should still be returned as Date
    assert_instance_of(Date, cells["B1"])
    assert_equal(Date.new(2024, 1, 1), cells["B1"])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips print area and print titles through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_print_area("A1:D20")
    writer.set_print_titles(rows: "1:3", cols: "A:B")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)

    pa = reader.print_area
    assert_equal("$A$1:$D$20", pa)

    pt = reader.print_titles
    assert_not_nil(pt)
    assert(pt.include?("$A:$B"), "Expected print titles to contain '$A:$B' but got '#{pt}'")
    assert(pt.include?("$1:$3"), "Expected print titles to contain '$1:$3' but got '#{pt}'")
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips hashed password sheet protection through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "protected")
    hp = Xlsxrb::Ooxml::Utils.hash_password("secret", spin_count: 500)
    writer.set_sheet_protection(**hp)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sp = reader.sheet_protection

    assert_equal("SHA-512", sp[:algorithm_name])
    assert_equal(hp[:hash_value], sp[:hash_value])
    assert_equal(hp[:salt_value], sp[:salt_value])
    assert_equal(500, sp[:spin_count])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips first page header/footer through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_header_footer(:first_header, "&CFirst Page")
    writer.set_header_footer(:first_footer, "&CPage &P")
    writer.set_header_footer(:different_first, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    hf = reader.header_footer

    assert_equal(true, hf[:different_first])
    assert_equal("&CFirst Page", hf[:first_header])
    assert_equal("&CPage &P", hf[:first_footer])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips extended page setup attributes through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_page_setup(:page_order, "overThenDown")
    writer.set_page_setup(:black_and_white, true)
    writer.set_page_setup(:draft, true)
    writer.set_page_setup(:first_page_number, 3)
    writer.set_page_setup(:use_first_page_number, true)
    writer.set_page_setup(:horizontal_dpi, 600)
    writer.set_page_setup(:vertical_dpi, 600)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ps = reader.page_setup

    assert_equal("overThenDown", ps[:page_order])
    assert_equal(true, ps[:black_and_white])
    assert_equal(true, ps[:draft])
    assert_equal(3, ps[:first_page_number])
    assert_equal(true, ps[:use_first_page_number])
    assert_equal(600, ps[:horizontal_dpi])
    assert_equal(600, ps[:vertical_dpi])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data validation showDropDown and imeMode through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_data_validation("A1:A10", type: "list",
                                         formula1: '"Yes,No"',
                                         hide_drop_down: true,
                                         ime_mode: "hiragana")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dvs = reader.data_validations

    assert_equal(1, dvs.size)
    dv = dvs.first
    assert_equal(true, dv[:hide_drop_down])
    assert_equal("hiragana", dv[:ime_mode])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips alignment readingOrder and justifyLastLine through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(alignment: { horizontal: "distributed", reading_order: 2, justify_last_line: true })
    writer.set_cell("A1", "RTL")
    writer.set_cell_style("A1", sid)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    styles = reader.cell_styles
    xf = styles.values.find { |s| s[:alignment]&.key?(:reading_order) }
    assert_not_nil(xf)
    assert_equal(2, xf[:alignment][:reading_order])
    assert_equal(true, xf[:alignment][:justify_last_line])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips font charset attribute through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(name: "MS Gothic", size: 11, family: 3, charset: 128)
    sid = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "test")
    writer.set_cell_style("A1", sid)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    styles = reader.cell_styles
    font = styles["A1"]&.dig(:font)
    assert_not_nil(font)
    assert_equal(128, font[:charset])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetFormatPr extended attributes through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_format(:default_row_height, 15)
    writer.set_sheet_format(:outline_level_row, 3)
    writer.set_sheet_format(:outline_level_col, 2)
    writer.set_sheet_format(:zero_height, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fmt = reader.sheet_format

    assert_equal(3, fmt[:outline_level_row])
    assert_equal(2, fmt[:outline_level_col])
    assert_equal(true, fmt[:zero_height])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips quotePrefix through writer and reader" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(quote_prefix: true)
    writer.set_cell("A1", "001234")
    writer.set_cell_style("A1", sid)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    styles = reader.cell_styles
    assert_equal(true, styles["A1"][:quote_prefix])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips showFormulas on sheet view" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_view(:show_formulas, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sv = reader.sheet_view
    assert_equal(true, sv[:show_formulas])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips codeName on sheet properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_sheet_property(:code_name, "MySheet")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal("MySheet", props[:code_name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook view visibility" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_workbook_view(:visibility, "hidden")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    wv = reader.workbook_views
    assert_equal("hidden", wv[:visibility])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips phonetic properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "hello")
    writer.set_phonetic_properties({ font_id: 1, type: "Hiragana", alignment: "center" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pp = reader.phonetic_properties
    assert_not_nil(pp)
    assert_equal(1, pp[:font_id])
    assert_equal("Hiragana", pp[:type])
    assert_equal("center", pp[:alignment])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips custom document properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.custom_property("Project", "Alpha", type: :string)
    writer.custom_property("Version", 42, type: :integer)
    writer.custom_property("Active", true, type: :boolean)
    writer.set_cell("A1", "data")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.custom_properties
    assert_equal(3, props.size)

    project = props.find { |p| p[:name] == "Project" }
    assert_equal("Alpha", project[:value])
    assert_equal(:string, project[:type])

    version = props.find { |p| p[:name] == "Version" }
    assert_equal(42, version[:value])
    assert_equal(:integer, version[:type])

    active = props.find { |p| p[:name] == "Active" }
    assert_equal(true, active[:value])
    assert_equal(:boolean, active[:type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips font shadow outline condense extend" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    fid = writer.add_font(name: "Arial", size: 12, shadow: true, outline: true, condense: true, extend: true)
    sid = writer.add_cell_style(font_id: fid)
    writer.set_cell("A1", "effects")
    writer.set_cell_style("A1", sid)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    styles = reader.cell_styles
    styled_font = styles.values.map { |s| s[:font] }.compact.find { |f| f[:shadow] }
    assert_not_nil(styled_font)
    assert_equal(true, styled_font[:shadow])
    assert_equal(true, styled_font[:outline])
    assert_equal(true, styled_font[:condense])
    assert_equal(true, styled_font[:extend])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetView showZeros, view, showOutlineSymbols, showRuler" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_view(:show_zeros, false)
    writer.set_sheet_view(:view, "pageBreakPreview")
    writer.set_sheet_view(:show_outline_symbols, false)
    writer.set_sheet_view(:show_ruler, false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sv = reader.sheet_view
    assert_equal(false, sv[:show_zeros])
    assert_equal("pageBreakPreview", sv[:view])
    assert_equal(false, sv[:show_outline_symbols])
    assert_equal(false, sv[:show_ruler])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetView topLeftCell, colorId, zoomScaleNormal, etc." do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sv = reader.sheet_view
    assert_equal(true, sv[:window_protection])
    assert_equal(false, sv[:default_grid_color])
    assert_equal(false, sv[:show_white_space])
    assert_equal("B5", sv[:top_left_cell])
    assert_equal(10, sv[:color_id])
    assert_equal(80, sv[:zoom_scale_normal])
    assert_equal(75, sv[:zoom_scale_sheet_layout_view])
    assert_equal(90, sv[:zoom_scale_page_layout_view])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips alignment relativeIndent" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    sid = writer.add_cell_style(alignment: { indent: 2, relative_indent: -1 })
    writer.set_cell("A1", "indented")
    writer.set_cell_style("A1", sid)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    styles = reader.cell_styles
    style = styles.values.find { |s| s[:alignment] && s[:alignment][:relative_indent] }
    assert_not_nil(style)
    assert_equal(-1, style[:alignment][:relative_indent])
    assert_equal(2, style[:alignment][:indent])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips row thickTop and thickBot" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_row_thick_top(1)
    writer.set_row_thick_bot(1)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ra = reader.row_attributes
    assert_equal(true, ra[1][:thick_top])
    assert_equal(true, ra[1][:thick_bot])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook properties extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_property(:code_name, "ThisWorkbook")
    writer.set_workbook_property(:filter_privacy, true)
    writer.set_workbook_property(:auto_compress_pictures, false)
    writer.set_workbook_property(:backup_file, true)
    writer.set_workbook_property(:show_objects, "placeholders")
    writer.set_workbook_property(:update_links, "never")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    wp = reader.workbook_properties
    assert_equal("ThisWorkbook", wp[:code_name])
    assert_equal(true, wp[:filter_privacy])
    assert_equal(false, wp[:auto_compress_pictures])
    assert_equal(true, wp[:backup_file])
    assert_equal("placeholders", wp[:show_objects])
    assert_equal("never", wp[:update_links])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook view extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    wv = reader.workbook_views
    assert_equal(false, wv[:show_horizontal_scroll])
    assert_equal(false, wv[:show_vertical_scroll])
    assert_equal(false, wv[:show_sheet_tabs])
    assert_equal(true, wv[:minimized])
    assert_equal(100, wv[:x_window])
    assert_equal(200, wv[:y_window])
    assert_equal(20_000, wv[:window_width])
    assert_equal(10_000, wv[:window_height])
    assert_equal(800, wv[:tab_ratio])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips calc properties extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_calc_property(:full_precision, false)
    writer.set_calc_property(:concurrent_calc, false)
    writer.set_calc_property(:concurrent_manual_count, 4)
    writer.set_calc_property(:force_full_calc, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cp = reader.calculation_properties
    assert_equal(false, cp[:full_precision])
    assert_equal(false, cp[:concurrent_calc])
    assert_equal(4, cp[:concurrent_manual_count])
    assert_equal(true, cp[:force_full_calc])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheet properties extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:filter_mode, true)
    writer.set_sheet_property(:published, false)
    writer.set_sheet_property(:fit_to_page, true)
    writer.set_sheet_property(:auto_page_breaks, false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sp = reader.sheet_properties
    assert_equal(true, sp[:filter_mode])
    assert_equal(false, sp[:published])
    assert_equal(true, sp[:fit_to_page])
    assert_equal(false, sp[:auto_page_breaks])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips border outline attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      left: { style: "thin" },
      outline: false
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "no-outline")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    border = cs["A1"][:border]
    assert_not_nil(border, "border should be present")
    assert_equal(false, border[:outline])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips border start, end, vertical, horizontal, and outline across Ooxml and Workbook load/write" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-border-ext-rt", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      start: { style: "thin", color: "FF112233" },
      end: { style: "medium", color: "FF445566" },
      vertical: { style: "dotted", color: "FF778899" },
      horizontal: { style: "dashed" },
      outline: false
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "ext-border")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    border = reader.cell_styles["A1"][:border]
    assert_equal("thin", border[:start][:style])
    assert_equal("medium", border[:end][:style])
    assert_equal("dotted", border[:vertical][:style])
    assert_equal("dashed", border[:horizontal][:style])
    assert_equal(false, border[:outline])

    loaded = Xlsxrb.load(xlsx_path)
    elem_xf = loaded.styles.cell_format(loaded.sheet(0)["A1"].style_index)
    elem_border = loaded.styles.border(elem_xf.border_id)
    assert_equal(:thin, elem_border.start.style)
    assert_equal(:medium, elem_border.end.style)
    assert_equal(:dotted, elem_border.vertical.style)
    assert_equal(:dashed, elem_border.horizontal.style)
    assert_false(elem_border.outline?)

    rewritten_bytes = Xlsxrb.write(loaded)
    reloaded = Xlsxrb.load(StringIO.new(rewritten_bytes))
    reloaded_xf = reloaded.styles.cell_format(reloaded.sheet(0)["A1"].style_index)
    reloaded_border = reloaded.styles.border(reloaded_xf.border_id)
    assert_equal(:thin, reloaded_border.start.style)
    assert_equal(:medium, reloaded_border.end.style)
    assert_equal(:dotted, reloaded_border.vertical.style)
    assert_equal(:dashed, reloaded_border.horizontal.style)
    assert_false(reloaded_border.outline?)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips font auto color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    font_id = writer.add_font(auto: true, size: 11, name: "Calibri")
    style_id = writer.add_cell_style(font_id: font_id)
    writer.set_cell("A1", "auto-color")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"), "A1 should have a style")
    font = cs["A1"][:font]
    assert_not_nil(font, "font should be present")
    assert_equal(true, font[:auto])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips headerFooter scaleWithDoc and alignWithMargins" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_header_footer(:odd_header, "&CHello")
    writer.set_header_footer(:scale_with_document, false)
    writer.set_header_footer(:align_with_margins, false)
    writer.set_cell("A1", "hf")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    hf = reader.header_footer
    assert_equal(false, hf[:scale_with_document])
    assert_equal(false, hf[:align_with_margins])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pageSetup copies, paperHeight, paperWidth, errors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_page_setup(:copies, 3)
    writer.set_page_setup(:paper_height, "297mm")
    writer.set_page_setup(:paper_width, "210mm")
    writer.set_page_setup(:cell_errors, "blank")
    writer.set_page_setup(:use_printer_defaults, false)
    writer.set_cell("A1", "ps")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ps = reader.page_setup
    assert_equal(3, ps[:copies])
    assert_equal("297mm", ps[:paper_height])
    assert_equal("210mm", ps[:paper_width])
    assert_equal("blank", ps[:cell_errors])
    assert_equal(false, ps[:use_printer_defaults])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips printOptions gridLinesSet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_print_option(:grid_lines_set, false)
    writer.set_cell("A1", "po")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    po = reader.print_options
    assert_equal(false, po[:grid_lines_set])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips conditional format stdDev" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.add_conditional_format("A1:A10",
                                  type: :above_average,
                                  standard_deviation: 2,
                                  differential_format_id: writer.add_dxf(font: { bold: true }))
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    rules = reader.conditional_formats
    rule = rules.find { |r| r[:type] == "aboveAverage" }
    assert_not_nil(rule, "should find above_average rule")
    assert_equal(2, rule[:standard_deviation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cfvo gte attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_conditional_format("A1:A10",
                                  type: :color_scale,
                                  color_scale: {
                                    thresholds: [{ type: :min }, { type: :number, value: "50", greater_than_or_equal: false }, { type: :max }],
                                    colors: [{ rgb: "FFFF0000" }, { rgb: "FFFFFF00" }, { rgb: "FF00FF00" }]
                                  })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    rules = reader.conditional_formats
    rule = rules.find { |r| r[:type] == "colorScale" }
    assert_not_nil(rule)
    cfvos = rule[:color_scale][:thresholds]
    assert_equal(false, cfvos[1][:greater_than_or_equal])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips column phonetic attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_column_attribute("A", :phonetic, true)
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ca = reader.column_attributes
    a_attrs = ca["A"]
    assert_not_nil(a_attrs, "column A should have attributes")
    assert_equal(true, a_attrs[:phonetic])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips named cell style iLevel, hidden, customBuiltin" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_named_cell_style(
      name: "Heading 1",
      builtin_id: 16,
      outline_level: 0,
      hidden: true,
      custom_builtin: true
    )
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ncs = reader.named_cell_styles
    heading = ncs.find { |cs| cs[:name] == "Heading 1" }
    assert_not_nil(heading, "should find Heading 1")
    assert_equal(0, heading[:outline_level])
    assert_equal(true, heading[:hidden])
    assert_equal(true, heading[:custom_builtin])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips xf pivotButton attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    style_id = writer.add_cell_style(pivot_button: true)
    writer.set_cell("A1", "pivot")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    assert(cs.key?("A1"))
    assert_equal(true, cs["A1"][:pivot_button])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetFormatPr thickTop and thickBottom" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_sheet_format(:default_row_height, 15)
    writer.set_sheet_format(:thick_top, true)
    writer.set_sheet_format(:thick_bottom, true)
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sfp = reader.sheet_format
    assert_equal(true, sfp[:thick_top])
    assert_equal(true, sfp[:thick_bottom])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dataValidations container options" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_data_validations_option(:disable_prompts, true)
    writer.set_data_validations_option(:x_window, 100)
    writer.set_data_validations_option(:y_window, 200)
    writer.add_data_validation("A1:A10", type: "whole", formula1: "1", formula2: "100")
    writer.set_cell("A1", 50)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dvo = reader.data_validations_options
    assert_equal(true, dvo[:disable_prompts])
    assert_equal(100, dvo[:x_window])
    assert_equal(200, dvo[:y_window])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips border vertical and horizontal sides" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    brd_id = writer.add_border(
      vertical: { style: "thin", color: "FF00FF00" },
      horizontal: { style: "dashed", color: "FF0000FF" }
    )
    style_id = writer.add_cell_style(border_id: brd_id)
    writer.set_cell("A1", "vh")
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cs = reader.cell_styles
    border = cs["A1"][:border]
    assert_not_nil(border)
    assert_equal("thin", border[:vertical][:style])
    assert_equal("FF00FF00", border[:vertical][:color])
    assert_equal("dashed", border[:horizontal][:style])
    assert_equal("FF0000FF", border[:horizontal][:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips break extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_row_break({ id: 10, min: 2, max: 8, manual: true, pivot_table: true })
    writer.set_cell("A1", "brk")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    brks = reader.row_breaks
    assert_equal(1, brks.size)
    brk = brks.first
    assert_equal(10, brk[:id])
    assert_equal(2, brk[:min])
    assert_equal(8, brk[:max])
    assert_equal(true, brk[:manual])
    assert_equal(true, brk[:pivot_table])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips row phonetic attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_row_phonetic(1)
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ra = reader.row_attributes
    assert_equal(true, ra[1][:ph])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips definedName extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_defined_name("MyName", "Sheet1!$A$1",
                            comment: "A comment", description: "A desc",
                            function: true, shortcut_key: "B")
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dns = reader.defined_names
    dn = dns.find { |d| d[:name] == "MyName" }
    assert_not_nil(dn)
    assert_equal("A comment", dn[:comment])
    assert_equal("A desc", dn[:description])
    assert_equal(true, dn[:function])
    assert_equal("B", dn[:shortcut_key])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fileVersion element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_file_version(:app_name, "xl")
    writer.set_file_version(:last_edited, "7")
    writer.set_file_version(:rup_build, "27425")
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fv = reader.file_version
    assert_equal("xl", fv[:app_name])
    assert_equal("7", fv[:last_edited])
    assert_equal("27425", fv[:rup_build])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fileSharing element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_file_sharing(:read_only_recommended, true)
    writer.set_file_sharing(:user_name, "TestUser")
    writer.set_cell("A1", "test")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fs = reader.file_sharing
    assert_equal(true, fs[:read_only_recommended])
    assert_equal("TestUser", fs[:user_name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips protectedRanges element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_protected_range(name: "EditArea", sqref: "A1:B10", password: "CCEE", security_descriptor: "O:BAG:BAD:")
    writer.add_protected_range(name: "SecureRange", sqref: "C1:D5", algorithm_name: "SHA-512",
                               hash_value: "abc123", salt_value: "salt456", spin_count: 100_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ranges = reader.protected_ranges
    assert_equal(2, ranges.size)

    assert_equal("A1:B10", ranges[0][:sqref])
    assert_equal("EditArea", ranges[0][:name])
    assert_equal("CCEE", ranges[0][:legacy_password_hash])
    assert_equal("O:BAG:BAD:", ranges[0][:security_descriptor])

    assert_equal("C1:D5", ranges[1][:sqref])
    assert_equal("SecureRange", ranges[1][:name])
    assert_equal("SHA-512", ranges[1][:algorithm_name])
    assert_equal("abc123", ranges[1][:hash_value])
    assert_equal("salt456", ranges[1][:salt_value])
    assert_equal(100_000, ranges[1][:spin_count])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips indexedColors and mruColors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_indexed_colors(%w[FF000000 FFFFFFFF FFFF0000])
    writer.set_mru_colors([{ rgb: "FF00FF00" }, { theme: 3, tint: 0.4 }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ic = reader.indexed_colors
    assert_equal(%w[FF000000 FFFFFFFF FFFF0000], ic)

    recent = reader.recent_colors
    assert_equal(2, recent.size)
    assert_equal("FF00FF00", recent[0][:rgb])
    assert_equal(3, recent[1][:theme])
    assert_in_delta(0.4, recent[1][:tint])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tableStyles in stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    dxf_id = writer.add_dxf(font: { bold: true })
    writer.set_table_styles_option(:default_table_style, "TableStyleMedium2")
    writer.set_table_styles_option(:default_pivot_style, "PivotStyleLight16")
    writer.add_table_style(name: "MyStyle", elements: [
                             { type: "wholeTable", differential_format_id: dxf_id },
                             { type: "headerRow", differential_format_id: dxf_id, size: 2 }
                           ], pivot: false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ts = reader.table_styles
    assert_equal("TableStyleMedium2", ts[:default_table_style])
    assert_equal("PivotStyleLight16", ts[:default_pivot_style])
    assert_equal(1, ts[:styles].size)

    style = ts[:styles][0]
    assert_equal("MyStyle", style[:name])
    assert_equal(false, style[:pivot])
    assert_equal(2, style[:elements].size)
    assert_equal("wholeTable", style[:elements][0][:type])
    assert_equal(dxf_id, style[:elements][0][:differential_format_id])
    assert_equal("headerRow", style[:elements][1][:type])
    assert_equal(2, style[:elements][1][:size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cellWatches element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 100)
    writer.set_cell("B2", 200)
    writer.add_cell_watch("A1")
    writer.add_cell_watch("B2")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    watches = reader.cell_watches
    assert_equal(%w[A1 B2], watches)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dataConsolidate element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_data_consolidate(
      function: "average", start_labels: true, left_labels: true, link: true,
      data_refs: [{ ref: "A1:B10", sheet: "Sheet1" }, { ref: "C1:D10", name: "Range2" }]
    )
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dc = reader.data_consolidate
    assert_equal("average", dc[:function])
    assert_equal(true, dc[:start_labels])
    assert_equal(true, dc[:left_labels])
    assert_equal(true, dc[:link])
    assert_equal(2, dc[:data_refs].size)
    assert_equal("A1:B10", dc[:data_refs][0][:ref])
    assert_equal("Sheet1", dc[:data_refs][0][:sheet])
    assert_equal("Range2", dc[:data_refs][1][:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetPr sync and transition attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:sync_horizontal, true)
    writer.set_sheet_property(:sync_vertical, true)
    writer.set_sheet_property(:sync_ref, "A1")
    writer.set_sheet_property(:transition_evaluation, true)
    writer.set_sheet_property(:transition_entry, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal(true, props[:sync_horizontal])
    assert_equal(true, props[:sync_vertical])
    assert_equal("A1", props[:sync_ref])
    assert_equal(true, props[:transition_evaluation])
    assert_equal(true, props[:transition_entry])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbookPr extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_property(:prompted_solutions, true)
    writer.set_workbook_property(:show_pivot_chart_filter, true)
    writer.set_workbook_property(:allow_refresh_query, true)
    writer.set_workbook_property(:publish_items, true)
    writer.set_workbook_property(:save_external_link_values, false)
    writer.set_workbook_property(:show_border_unselected_tables, false)
    writer.set_workbook_property(:date_compatibility, false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    wp = reader.workbook_properties
    assert_equal(true, wp[:prompted_solutions])
    assert_equal(true, wp[:show_pivot_chart_filter])
    assert_equal(true, wp[:allow_refresh_query])
    assert_equal(true, wp[:publish_items])
    assert_equal(false, wp[:save_external_link_values])
    assert_equal(false, wp[:show_border_unselected_tables])
    assert_equal(false, wp[:date_compatibility])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips scenarios element" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sc = reader.scenarios
    assert_equal(0, sc[:current])
    assert_equal(0, sc[:show])
    assert_equal(1, sc[:scenarios].size)

    scenario = sc[:scenarios][0]
    assert_equal("Best Case", scenario[:name])
    assert_equal("Admin", scenario[:user])
    assert_equal("Optimistic", scenario[:comment])
    assert_equal(2, scenario[:input_cells].size)
    assert_equal("A1", scenario[:input_cells][0][:r])
    assert_equal("200", scenario[:input_cells][0][:val])
    assert_equal("B1", scenario[:input_cells][1][:r])
    assert_equal("300", scenario[:input_cells][1][:val])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips outlinePr applyStyles attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:apply_styles, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal(true, props[:apply_styles])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips outlinePr showOutlineSymbols attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:show_outline_symbols, false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal(false, props[:show_outline_symbols])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tabColor indexed attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:tab_color_indexed, 10)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal(10, props[:tab_color_indexed])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tabColor auto attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:tab_color_auto, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    props = reader.sheet_properties
    assert_equal(true, props[:tab_color_auto])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fileRecoveryPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_file_recovery_property(:auto_recover, false)
    writer.set_file_recovery_property(:crash_save, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    frp = reader.file_recovery_properties
    assert_equal(false, frp[:auto_recover])
    assert_equal(true, frp[:crash_save])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sheetCalcPr fullCalcOnLoad" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_sheet_property(:full_calculation_on_load, true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal({ full_calculation_on_load: true }, reader.sheet_calculation_properties)
    refute(reader.sheet_properties.key?(:full_calculation_on_load))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips table extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.add_table("A1:B5", columns: %w[Name Age],
                              header_row_count: 0, published: true, comment: "My table",
                              insert_row: true, insert_row_shift: true,
                              header_row_differential_format_id: 1, data_differential_format_id: 2, totals_row_differential_format_id: 3)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    assert_equal(1, tbls.size)
    tbl = tbls[0]
    assert_equal(0, tbl[:header_row_count])
    assert_equal(true, tbl[:published])
    assert_equal("My table", tbl[:comment])
    assert_equal(true, tbl[:insert_row])
    assert_equal(true, tbl[:insert_row_shift])
    assert_equal(1, tbl[:header_row_differential_format_id])
    assert_equal(2, tbl[:data_differential_format_id])
    assert_equal(3, tbl[:totals_row_differential_format_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips table border dxfId, cellStyle, tableType, connectionId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_cell("B1", "Age")
    writer.add_table("A1:B5", columns: %w[Name Age],
                              header_row_border_differential_format_id: 10,
                              table_border_differential_format_id: 11,
                              totals_row_border_differential_format_id: 12,
                              header_row_cell_style: "HeaderStyle",
                              totals_row_cell_style: "TotalsStyle",
                              table_type: "queryTable")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    tbls = reader.tables
    tbl = tbls[0]
    assert_equal(10, tbl[:header_row_border_differential_format_id])
    assert_equal(11, tbl[:table_border_differential_format_id])
    assert_equal(12, tbl[:totals_row_border_differential_format_id])
    assert_equal("HeaderStyle", tbl[:header_row_cell_style])
    assert_equal("TotalsStyle", tbl[:totals_row_cell_style])
    assert_equal("queryTable", tbl[:table_type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips ignoredErrors" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "123")
    writer.add_ignored_error(sqref: "A1", number_stored_as_text: true, formula_range: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    errors = reader.ignored_errors
    assert_equal(1, errors.size)
    assert_equal("A1", errors[0][:sqref])
    assert_equal(true, errors[0][:number_stored_as_text])
    assert_equal(true, errors[0][:formula_range])
    assert_nil(errors[0][:evaluation_error])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips definedName functionGroupId customMenu help statusBar" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_defined_name("Func1", "Sheet1!$A$1",
                            function_group_id: 3, custom_menu: "CM",
                            help: "H", status_bar: "SB")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    dns = reader.defined_names
    dn = dns.find { |d| d[:name] == "Func1" }
    assert_not_nil(dn)
    assert_equal(3, dn[:function_group_id])
    assert_equal("CM", dn[:custom_menu])
    assert_equal("H", dn[:help])
    assert_equal("SB", dn[:status_bar])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips conditionalFormatting pivot attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_conditional_format("A1:A5", type: :cell_is, operator: :greater_than,
                                           formulas: "3", differential_format_id: 0, priority: 1, pivot: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
    assert_equal(true, cfs[0][:pivot])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips comment guid and shapeId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "val")
    writer.add_comment("A1", "Note", guid: "{AABBCCDD-1122-3344-5566-778899AABBCC}", shape_id: 2048)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cmnts = reader.comments
    assert_equal(1, cmnts.size)
    assert_equal("{AABBCCDD-1122-3344-5566-778899AABBCC}", cmnts[0][:guid])
    assert_equal(2048, cmnts[0][:shape_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips autoFilter extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Name")
    writer.set_auto_filter("A1:B10")
    writer.add_filter_column(0, { type: :filters, values: %w[X],
                                  date_group_items: [{ date_time_grouping: "month", year: 2023, month: 6 }],
                                  hidden_button: true })
    writer.add_filter_column(1, { type: :dynamic, dynamic_type: "aboveAverage",
                                  value: 50.0, max_value: 100.0 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fcs = reader.filter_columns
    assert_equal(true, fcs[0][:hidden_button])
    assert_equal(1, fcs[0][:date_group_items].size)
    dg = fcs[0][:date_group_items][0]
    assert_equal("month", dg[:date_time_grouping])
    assert_equal(2023, dg[:year])
    assert_equal(6, dg[:month])
    assert_equal(50.0, fcs[1][:value])
    assert_equal(100.0, fcs[1][:max_value])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips selection pane and activeCellId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_selection("C3", sqref: "C3", pane: "bottomLeft", active_cell_id: 2)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    sel = reader.selection
    assert_equal("C3", sel[:active_cell])
    assert_equal("bottomLeft", sel[:pane])
    assert_equal(2, sel[:active_cell_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pane activePane attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_freeze_pane(row: 2, col: 1)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pane = reader.freeze_pane
    assert_equal(:frozen, pane[:state])
    assert_equal("bottomRight", pane[:active_pane])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips sortState extended attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "X")
    writer.set_auto_filter("A1:B10")
    writer.set_sort_state("A2:B10",
                          [{ ref: "A2:A10", sort_by: "value", custom_list: "a,b,c" }],
                          column_sort: true, sort_method: "stroke")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    ss = reader.sort_state
    assert_equal(true, ss[:column_sort])
    assert_equal("stroke", ss[:sort_method])
    sc = ss[:conditions][0]
    assert_equal("value", sc[:sort_by])
    assert_equal("a,b,c", sc[:custom_list])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reader parses border start and end elements from Strict format" do
    # Simulate reading styles XML with start/end border elements (ISO 29500 Strict)
    require "xlsxrb/ooxml/reader"
    styles_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <borders count="1">
          <border>
            <left/><right/><top/><bottom/><diagonal/>
            <start style="thin"><color rgb="FF0000FF"/></start>
            <end style="double"><color rgb="FFFF0000"/></end>
          </border>
        </borders>
      </styleSheet>
    XML
    listener = Xlsxrb::Ooxml::Reader::StylesListener.new
    parser = REXML::Parsers::SAX2Parser.new(styles_xml)
    parser.listen(listener)
    parser.parse
    bdr = listener.borders[0]
    assert_equal("thin", bdr[:start][:style])
    assert_equal("double", bdr[:end][:style])
  end

  test "reader parses xf applyXxx attributes" do
    require "xlsxrb/ooxml/reader"
    styles_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cellXfs count="1">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"
              applyNumberFormat="1" applyFont="0" applyFill="1" applyBorder="0"
              applyAlignment="1" applyProtection="0"/>
        </cellXfs>
      </styleSheet>
    XML
    listener = Xlsxrb::Ooxml::Reader::StylesListener.new
    parser = REXML::Parsers::SAX2Parser.new(styles_xml)
    parser.listen(listener)
    parser.parse
    xf = listener.cell_formats[0]
    assert_equal(true, xf[:apply_number_format])
    assert_equal(false, xf[:apply_font])
    assert_equal(true, xf[:apply_fill])
    assert_equal(false, xf[:apply_border])
    assert_equal(true, xf[:apply_alignment])
    assert_equal(false, xf[:apply_protection])
  end

  test "round-trips iconSet percent attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_conditional_format("A1:A5", type: :icon_set, priority: 1,
                                           icon_set: { icon_style: :three_arrows, percent: false,
                                                       thresholds: [{ type: :min }, { type: :number, value: "33" }, { type: :number, value: "67" }] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    cfs = reader.conditional_formats
    assert_equal(1, cfs.size)
    assert_equal(false, cfs[0][:icon_set][:percent])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips workbook conformance attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.set_workbook_property(:conformance, "transitional")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    assert_equal("transitional", reader.conformance)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "parses location rowPageCount and colPageCount from pivot table XML" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PT1">
        <location ref="E1:F5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="2" colPageCount="3"/>
        <pivotFields count="1"><pivotField axis="axisRow" showAll="1"/></pivotFields>
        <rowFields count="1"><field x="0"/></rowFields>
        <dataFields count="0"/>
      </pivotTableDefinition>
    XML
    listener = Xlsxrb::Ooxml::Reader::PivotTableListener.new
    parser = REXML::Parsers::SAX2Parser.new(xml)
    parser.listen(listener)
    parser.parse
    pt = listener.pivot_table
    assert_equal 2, pt[:row_page_count]
    assert_equal 3, pt[:column_page_count]
  end

  test "round-trips chart grouping and barDir" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-chart-grp", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "a")
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!$A$1:$A$1", values: "Sheet1!$A$1:$A$1" }],
                     title: "Stacked",
                     grouping: "stacked",
                     bar_direction: "bar")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:stacked, charts[0][:grouping])
    assert_equal(:bar, charts[0][:bar_direction])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotCacheDefinition optional attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-pivot-cache", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           cache: { save_data: false, enable_refresh: false, refreshed_by: "Bot", refreshed_version: 6,
                                    created_version: 5, record_count: 99, optimize_memory: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    assert_equal(1, pts.size)
    cache = pts[0][:cache]
    assert_equal(false, cache[:save_data])
    assert_equal(false, cache[:enable_refresh])
    assert_equal("Bot", cache[:refreshed_by])
    assert_equal(6, cache[:refreshed_version])
    assert_equal(5, cache[:created_version])
    assert_equal(99, cache[:record_count])
    assert_equal(true, cache[:optimize_memory])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cacheField caption, formula, and numFmtId" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-cache-field", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           field_names: %w[Cat Val],
                           field_attrs: {
                             0 => { cache_caption: "Category", cache_formula: "='Sheet1'!A1", cache_number_format_id: 49 }
                           })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    cache = pts[0][:cache]
    assert_equal(2, cache[:fields].size)
    assert_equal("Cat", cache[:fields][0][:name])
    assert_equal("Category", cache[:fields][0][:caption])
    assert_equal("='Sheet1'!A1", cache[:fields][0][:formula])
    assert_equal(49, cache[:fields][0][:number_format_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips worksheetSource name attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-ws-source", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           source_name: "MyNamedRange")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    cache = pts[0][:cache]
    # Excel does not open a file with a name next to the sheet and the range.
    assert_equal([nil, nil, "MyNamedRange"], cache.values_at(:source_sheet, :source_ref, :source_name))
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cacheField sharedItems" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-shared-items", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           column_fields: [1],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           items: { 0 => %w[A B C], 1 => %w[East West] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    cache = pts[0][:cache]
    assert_equal(3, cache[:fields].size)
    assert_equal(%w[A B C], cache[:fields][0][:shared_items])
    assert_equal(%w[East West], cache[:fields][1][:shared_items])
    assert_nil(cache[:fields][2][:shared_items])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cacheSource type attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-cache-source", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    cache = pts[0][:cache]
    assert_equal("worksheet", cache[:source_type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "parses sharedItems date, missing, and error elements" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <cacheFields count="1">
          <cacheField name="Mixed" numFmtId="0">
            <sharedItems count="5">
              <s v="Hello"/>
              <n v="42"/>
              <d v="2024-01-15T00:00:00"/>
              <m/>
              <e v="#N/A"/>
            </sharedItems>
          </cacheField>
        </cacheFields>
      </pivotCacheDefinition>
    XML

    parser = REXML::Parsers::SAX2Parser.new(xml)
    listener = Xlsxrb::Ooxml::Reader::PivotCacheDefinitionListener.new
    parser.listen(listener)
    parser.parse
    items = listener.cache_definition[:fields][0][:shared_items]
    assert_equal(5, items.size)
    assert_equal("Hello", items[0])
    assert_equal(42.0, items[1])
    assert_equal(Date.new(2024, 1, 15), items[2])
    assert_nil(items[3])
    assert_equal("#N/A", items[4])
  end

  test "round-trips pivotCacheRecords" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-cache-records", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Category")
    writer.set_cell("B1", "Region")
    writer.set_cell("C1", "Amount")
    writer.add_pivot_table("Sheet1!A1:C4",
                           row_fields: [0],
                           column_fields: [1],
                           data_fields: [{ field: 2, name: "Sum of Amount", subtotal: :sum }],
                           field_names: %w[Category Region Amount],
                           items: { 0 => %w[A B C], 1 => %w[East West] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pts = reader.pivot_tables
    cache = pts[0][:cache]
    records = cache[:records]
    assert_not_nil(records)
    assert_equal(3, records.size)
    # Each record has 3 fields: x (field item index), x, n (number)
    assert_equal(3, records[0].size)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "parses pivotCacheRecords with mixed element types" do
    xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2">
        <r>
          <x v="0"/>
          <s v="Hello"/>
          <n v="42"/>
          <b v="1"/>
          <d v="2024-01-15T00:00:00"/>
          <m/>
          <e v="#REF!"/>
        </r>
        <r>
          <x v="1"/>
          <s v="World"/>
          <n v="99.5"/>
          <b v="0"/>
          <d v="2024-06-30T00:00:00"/>
          <m/>
          <e v="#N/A"/>
        </r>
      </pivotCacheRecords>
    XML

    parser = REXML::Parsers::SAX2Parser.new(xml)
    listener = Xlsxrb::Ooxml::Reader::PivotCacheRecordsListener.new([{ shared_items: %w[a b] }])
    parser.listen(listener)
    parser.parse
    records = listener.records
    assert_equal(2, records.size)
    assert_equal(7, records[0].size)
    assert_equal("a", records[0][0])
    assert_equal("Hello", records[0][1])
    assert_same(42, records[0][2])
    assert_equal(true, records[0][3])
    assert_equal(Date.new(2024, 1, 15), records[0][4])
    assert_nil(records[0][5])
    assert_equal("#REF!", records[0][6])
    assert_equal("b", records[1][0])
    assert_equal(false, records[1][3])
  end

  test "round-trips fonts from stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_font(size: 14, name: "Arial", bold: true, color: "FFFF0000")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fonts = reader.fonts
    assert_operator(fonts.size, :>=, 2)
    custom = fonts.find { |f| f[:name] == "Arial" && f[:size] == 14.0 } # rubocop:disable Lint/FloatComparison
    assert_not_nil(custom)
    assert_equal(true, custom[:bold])
    assert_equal("FFFF0000", custom[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips fills from stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_fill(pattern_type: "solid", foreground_color: "FFFFFF00")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    fills = reader.fills
    assert_operator(fills.size, :>=, 3)
    custom = fills.find { |f| f[:foreground_color] == "FFFFFF00" }
    assert_not_nil(custom)
    assert_equal("solid", custom[:pattern_type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips borders from stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_border(left: { style: "thin", color: "FF000000" }, right: { style: "medium" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    borders = reader.borders
    assert_operator(borders.size, :>=, 2)
    custom = borders.find { |b| b[:left] && b[:left][:style] == "thin" }
    assert_not_nil(custom)
    assert_equal("FF000000", custom[:left][:color])
    assert_equal("medium", custom[:right][:style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips number_formats from stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    fmt_id = writer.add_number_format("#,##0.00")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    nf = reader.number_formats
    assert_equal("#,##0.00", nf[fmt_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips cell_xfs from stylesheet" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    font_id = writer.add_font(size: 12, name: "Arial", bold: true)
    style_id = writer.add_cell_style(font_id: font_id, number_format_id: 0)
    writer.set_cell_style("A1", style_id)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    xfs = reader.cell_xfs
    assert_operator(xfs.size, :>=, 2)
    custom = xfs.find { |xf| xf[:font_id] == font_id }
    assert_not_nil(custom)
    assert_equal(0, custom[:number_format_id])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotField defaultSubtotal, insertBlankRow, insertPageBreak, includeNewItemsInFilter" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    field = pt[:fields].first
    assert_equal(false, field[:default_subtotal])
    assert_equal(true, field[:insert_blank_row])
    assert_equal(true, field[:insert_page_break])
    assert_equal(true, field[:include_new_items_in_filter])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableDefinition extended display and layout attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    assert_equal(false, pt[:multiple_field_filters])
    assert_equal(false, pt[:show_drill])
    assert_equal(false, pt[:show_data_tips])
    assert_equal(false, pt[:enable_drill])
    assert_equal(false, pt[:show_member_property_tips])
    assert_equal(true, pt[:item_print_titles])
    assert_equal(true, pt[:field_print_titles])
    assert_equal(false, pt[:preserve_formatting])
    assert_equal(true, pt[:page_over_then_down])
    assert_equal(3, pt[:page_wrap])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableDefinition compactData and outlineData" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           compact_data: false, outline_data: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    assert_equal(false, pt[:compact_data])
    assert_equal(true, pt[:outline_data])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableDefinition showMultipleLabel and showDataDropDown" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           show_multiple_label: false, show_data_drop_down: false)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    assert_equal(false, pt[:show_multiple_label])
    assert_equal(false, pt[:show_data_drop_down])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivotTableDefinition editData and disableFieldList" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           edit_data: true, disable_field_list: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    assert_equal(true, pt[:edit_data])
    assert_equal(true, pt[:disable_field_list])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips pivot table visualTotals and printDrill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", "Val")
    writer.set_cell("A2", "X")
    writer.set_cell("B2", 1)
    writer.add_pivot_table("Sheet1!A1:B2",
                           row_fields: [0],
                           data_fields: [{ field: 1, name: "Sum", subtotal: :sum }],
                           visual_totals: false, print_drill: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    pt = reader.pivot_tables.first
    assert_equal(false, pt[:visual_totals])
    assert_equal(true, pt[:print_drill])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart plotVisOnly and dispBlanksAs attributes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     plot_visible_only: true, display_blanks_as: "zero")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:plot_visible_only])
    assert_equal(:zero, chart[:display_blanks_as])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart varyColors attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1" }],
                     vary_colors: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:vary_colors])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart style attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     style: 26)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(26, chart[:style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips legend overlay attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     legend: { position: "b", overlay: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:bottom, chart[:legend][:position])
    assert_equal(true, chart[:legend][:overlay])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips autoTitleDeleted attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     auto_title_deleted: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:auto_title_deleted])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips roundedCorners attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     rounded_corners: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:rounded_corners])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips showBubbleSize data label attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_bubble_size: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:data_labels][:show_bubble_size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data label separator" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, separator: ", " })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(", ", chart[:data_labels][:separator])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data label position" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { position: "outEnd", show_value: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:out_end, chart[:data_labels][:position])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis tickLblPos" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { tick_label_position: "low" },
                     value_axis: { tick_label_position: "none" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:low, chart[:category_axis][:tick_label_position])
    assert_equal(:none, chart[:value_axis][:tick_label_position])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis majorGridlines" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { major_gridlines: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal({}, chart[:value_axis][:major_gridlines])
    assert_nil(chart[:category_axis][:major_gridlines])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis minorGridlines" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { minor_gridlines: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal({}, chart[:category_axis][:minor_gridlines])
    assert_nil(chart[:value_axis][:minor_gridlines])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips gridlines with spPr formatting" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { major_gridlines: { line: { color: "CCCCCC", width: 0.5, dash: :dash } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    gl = chart[:value_axis][:major_gridlines]
    assert_instance_of(Hash, gl)
    assert_equal("CCCCCC", gl[:line][:color][:rgb])
    assert_equal(0.5, gl[:line][:width])
    assert_equal(:dash, gl[:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips showDLblsOverMax attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     show_data_labels_over_max: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:show_data_labels_over_max])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis delete attribute" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { delete: true },
                     value_axis: { delete: false })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:category_axis][:delete])
    assert_equal(false, chart[:value_axis][:delete])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis orientation" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { orientation: "maxMin" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:min_max, chart[:category_axis][:orientation])
    assert_equal(:max_min, chart[:value_axis][:orientation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips gapWidth and overlap for bar charts" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     gap_width: 200, overlap: -25)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(200, chart[:gap_width])
    assert_equal(-25, chart[:overlap])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips view3D properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     view_3d: { rotation_x: 15, rotation_y: 20, right_angle_axes: true, perspective: 15,
                                height_percent: 150, depth_percent: 200 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    v3d = chart[:view_3d]
    assert_equal(15, v3d[:rotation_x])
    assert_equal(20, v3d[:rotation_y])
    assert_equal(true, v3d[:right_angle_axes])
    assert_equal(15.0, v3d[:perspective])
    assert_equal(150, v3d[:height_percent])
    assert_equal(200, v3d[:depth_percent])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis numFmt properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { number_format: { format_code: "General", source_linked: true } },
                     value_axis: { number_format: { format_code: "0.00", source_linked: false } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("General", chart[:category_axis][:number_format][:format_code])
    assert_equal(true, chart[:category_axis][:number_format][:source_linked])
    assert_equal("0.00", chart[:value_axis][:number_format][:format_code])
    assert_equal(false, chart[:value_axis][:number_format][:source_linked])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis tick mark properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { major_tick_mark: "out", minor_tick_mark: "in" },
                     value_axis: { major_tick_mark: "cross", minor_tick_mark: "none" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:out, chart[:category_axis][:major_tick_mark])
    assert_equal(:in, chart[:category_axis][:minor_tick_mark])
    assert_equal(:cross, chart[:value_axis][:major_tick_mark])
    assert_equal(:none, chart[:value_axis][:minor_tick_mark])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis crosses properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { crosses: "autoZero" },
                     value_axis: { crosses: "max" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:auto_zero, chart[:category_axis][:crosses])
    assert_equal(:max, chart[:value_axis][:crosses])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips val axis crossBetween, majorUnit, minorUnit" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { cross_between: "between", major_unit: 10, minor_unit: 2 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:between, chart[:value_axis][:cross_between])
    assert_equal(10.0, chart[:value_axis][:major_unit])
    assert_equal(2.0, chart[:value_axis][:minor_unit])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis scaling min and max" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { min: 0, max: 100 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(100.0, chart[:value_axis][:max])
    assert_equal(0.0, chart[:value_axis][:min])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis logBase" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { log_base: 10 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(10.0, chart[:value_axis][:log_base])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips firstSliceAng and holeSize" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :doughnut,
                     series: [{ values: "Sheet1!$A$1" }],
                     first_slice_angle: 90, hole_size: 50)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(90, chart[:first_slice_angle])
    assert_equal(50, chart[:hole_size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips smooth and marker for line charts" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     smooth: true, marker: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:smooth])
    assert_equal(true, chart[:marker])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips scatterStyle and radarStyle" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :scatter,
                     series: [{ values: "Sheet1!$A$1" }],
                     scatter_style: "smoothMarker")
    writer.add_chart(type: :radar,
                     series: [{ values: "Sheet1!$A$1" }],
                     radar_style: "filled")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:smooth_marker, charts[0][:scatter_style])
    assert_equal(:filled, charts[1][:radar_style])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips configurable axPos on axes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { position: "t" },
                     value_axis: { position: "r" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:top, chart[:category_axis][:position])
    assert_equal(:right, chart[:value_axis][:position])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips gapDepth and bar_shape for 3D bar charts" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar3d,
                     series: [{ values: "Sheet1!$A$1" }],
                     gap_depth: 150, bar_shape: "cylinder")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(150, chart[:gap_depth])
    assert_equal(:cylinder, chart[:bar_shape])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads the 3D bubbles of a chart from its first series" do
    read = lambda do |*values|
      series = values.map { |value| "<c:ser><c:idx val=\"0\"/>#{"<c:bubble3D val=\"#{value}\"/>" if value}</c:ser>" }.join
      xml = "<c:chartSpace xmlns:c=\"c\"><c:chart><c:plotArea><c:bubbleChart>#{series}</c:bubbleChart></c:plotArea></c:chart></c:chartSpace>"
      Xlsxrb::Ooxml::Reader::ChartListener.read(xml)[:bubble_3d]
    end
    assert_equal(true, read.call(1, 0))
    assert_equal(false, read.call(0, 1))
    assert_equal(true, read.call(nil, 1))
    assert_nil(read.call(nil))
  end

  test "round-trips bubble chart properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bubble,
                     series: [{ values: "Sheet1!$A$1" }],
                     bubble_3d: true, bubble_scale: 200,
                     show_negative_bubbles: false, size_represents: "w")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:bubble_3d])
    assert_equal(200, chart[:bubble_scale])
    assert_equal(false, chart[:show_negative_bubbles])
    assert_equal(:width, chart[:size_represents])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips crossesAt on cat and val axes" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { crosses_at: 3.5 },
                     value_axis: { crosses_at: 10.0 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_in_delta(3.5, chart[:category_axis][:crosses_at])
    assert_in_delta(10.0, chart[:value_axis][:crosses_at])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips wireframe for surface chart" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     wireframe: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:wireframe])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips surface3DChart type" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :surface3d,
                     series: [{ values: "Sheet1!$A$1" }],
                     wireframe: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:surface3d, chart[:type])
    assert_equal(true, chart[:wireframe])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart data_table" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_table: { show_horizontal_border: true, show_keys: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_not_nil(chart[:data_table])
    assert_equal(true, chart[:data_table][:show_horizontal_border])
    assert_equal(true, chart[:data_table][:show_keys])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series fill_color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", fill: { color: "00FF00" } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(1, chart[:series].size)
    assert_equal("00FF00", chart[:series][0][:fill][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips 3D chart serAx axis properties" do
    xlsx_bytes = Xlsxrb.write do |wb|
      wb.sheet("S1") do |s|
        s.row(["A", 1, 2])
        s.chart(
          type: :surface3d,
          series: [{ values: "S1!$B$1:$C$1" }],
          series_axis: { orientation: :max_min, delete: true, position: :top, major_tick_mark: :out, minor_tick_mark: :in,
                         tick_label_position: :high, tick_label_skip: 2, tick_mark_skip: 3 }
        )
      end
    end

    loaded = Xlsxrb.load(StringIO.new(xlsx_bytes))
    resaved = Xlsxrb.write(without_kept_parts(loaded))
    reloaded = Xlsxrb.load(StringIO.new(resaved))

    [loaded, reloaded].each do |wb|
      chart = wb.sheet(0).charts.first.to_h
      assert_equal(:max_min, chart[:series_axis][:orientation])
      assert_equal(true, chart[:series_axis][:delete])
      assert_equal(:top, chart[:series_axis][:position])
      assert_equal(:out, chart[:series_axis][:major_tick_mark])
      assert_equal(:in, chart[:series_axis][:minor_tick_mark])
      assert_equal(:high, chart[:series_axis][:tick_label_position])
      assert_equal(2, chart[:series_axis][:tick_label_skip])
      assert_equal(3, chart[:series_axis][:tick_mark_skip])
    end

    Tempfile.create(["xlsxrb-serax", ".xlsx"]) do |f|
      f.binmode
      f.write(resaved)
      f.flush
      chart = Xlsxrb::Ooxml::Reader.new(f.path).charts.first
      assert_equal(:max_min, chart[:series_axis][:orientation])
      assert_equal(true, chart[:series_axis][:delete])
      assert_equal(:top, chart[:series_axis][:position])
      assert_equal(:out, chart[:series_axis][:major_tick_mark])
      assert_equal(:in, chart[:series_axis][:minor_tick_mark])
      assert_equal(:high, chart[:series_axis][:tick_label_position])
      assert_equal(2, chart[:series_axis][:tick_label_skip])
      assert_equal(3, chart[:series_axis][:tick_mark_skip])
    end
  end

  test "round-trips chart plot_area_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     plot_area: { fill: { color: "CCCCCC" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("CCCCCC", chart[:plot_area][:fill][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart legend entries" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }, { values: "Sheet1!$A$2" }],
                     legend: { position: "b", entries: [{ index: 1, delete: true }] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:bottom, chart[:legend][:position])
    assert_equal(1, chart[:legend][:entries].size)
    assert_equal(1, chart[:legend][:entries][0][:index])
    assert_equal(true, chart[:legend][:entries][0][:delete])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series line_color and line_width" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1", line: { color: "0000FF", width: 2 } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("0000FF", chart[:series][0][:line][:color][:rgb])
    assert_equal(2.0, chart[:series][0][:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series with both fill_color and line_color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", fill: { color: "FF0000" }, line: { color: "0000FF", width: 1.5 } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("FF0000", chart[:series][0][:fill][:color][:rgb])
    assert_equal("0000FF", chart[:series][0][:line][:color][:rgb])
    assert_in_delta(1.5, chart[:series][0][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series marker symbol and size" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1", marker: { symbol: "square", size: 6 } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:square, chart[:series][0][:marker][:symbol])
    assert_equal(6, chart[:series][0][:marker][:size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series marker fill and line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", size: 6, fill: { color: "FF0000" }, line: { color: "000000", width: 1 } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(:circle, ser[:marker][:symbol])
    assert_equal("FF0000", ser[:marker][:fill][:color][:rgb])
    assert_equal("000000", ser[:marker][:line][:color][:rgb])
    assert_equal(1.0, ser[:marker][:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips series marker line dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", line: { color: "000000", dash: :dash } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(:dash, ser[:marker][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips series marker noFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", fill: { none: true } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(true, ser[:marker][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips series marker no line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                marker: { symbol: "circle", fill: { color: "FF0000" }, line: { none: true } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(true, ser[:marker][:line][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series invertIfNegative" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", invert_if_negative: true }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(true, ser[:invert_if_negative])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series and dPt explosion" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1", explosion: 25,
                                data_points: [{ index: 0, explosion: 50 }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(25, ser[:explosion])
    assert_equal(50, ser[:data_points].first[:explosion])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips scatter chart xVal and yVal as cat_ref and val_ref" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :scatter,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal("Sheet1!$A$1", ser[:categories])
    assert_equal("Sheet1!$B$1", ser[:values])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips error bars on series" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { direction: "y", bar_type: "both",
                                              value_type: "fixedVal", no_end_cap: true, value: 5 } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    eb = chart[:series].first[:error_bars].first
    assert_equal(:y, eb[:direction])
    assert_equal(:both, eb[:bar_type])
    assert_equal(:fixed_value, eb[:value_type])
    assert_equal(true, eb[:no_end_cap])
    assert_equal(5.0, eb[:value])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips error bars spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { direction: "y", bar_type: "both", value_type: "fixedVal", value: 5, line: { color: "00FF00", width: 1.5, dash: :large_dash } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    eb = chart[:series].first[:error_bars].first
    assert_not_nil(eb)
    assert_equal("00FF00", eb[:line][:color][:rgb])
    assert_in_delta(1.5, eb[:line][:width])
    assert_equal(:large_dash, eb[:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips custom error bars with plus and minus references" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    eb = chart[:series].first[:error_bars].first
    assert_not_nil(eb)
    assert_equal(:custom, eb[:value_type])
    assert_equal("Sheet1!$B$1", eb[:plus])
    assert_equal("Sheet1!$C$1", eb[:minus])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips per-series shape on bar chart" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :bar3d,
                     series: [{ values: "Sheet1!$A$1", shape: "cone" },
                              { values: "Sheet1!$A$2", shape: "pyramid" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:cone, chart[:series][0][:shape])
    assert_equal(:pyramid, chart[:series][1][:shape])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips multiple errBars per series on scatter chart" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("B1", 2)
    writer.add_chart(type: :scatter,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1",
                                error_bars: [
                                  { direction: "x", bar_type: "both", value_type: "fixedVal", value: 0.5 },
                                  { direction: "y", bar_type: "both", value_type: "fixedVal", value: 1.0 }
                                ] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series][0]

    assert_equal(2, ser[:error_bars].size)
    assert_equal(:x, ser[:error_bars][0][:direction])
    assert_equal(0.5, ser[:error_bars][0][:value])
    assert_equal(:y, ser[:error_bars][1][:direction])
    assert_equal(1.0, ser[:error_bars][1][:value])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips per-series data labels" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                data_labels: { show_value: true, position: "outEnd" } },
                              { values: "Sheet1!$A$2" }],
                     data_labels: { show_category_name: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser0 = chart[:series][0]
    assert_equal(true, ser0[:data_labels][:show_value])
    assert_equal(:out_end, ser0[:data_labels][:position])
    ser1 = chart[:series][1]
    assert_equal(true, ser1[:data_labels][:show_category_name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis font properties" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { font: { size: 12, bold: true, color: "FF0000", name: "Arial" } },
                     value_axis: { font: { size: 10, italic: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    cf = chart[:category_axis][:font]
    assert_equal(12.0, cf[:size])
    assert_equal(true, cf[:bold])
    assert_equal("FF0000", cf[:color][:rgb])
    assert_equal("Arial", cf[:name])
    vf = chart[:value_axis][:font]
    assert_equal(10.0, vf[:size])
    assert_equal(true, vf[:italic])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips title overlay" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Test", overlay: true },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:title][:overlay])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips custom series order" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1", order: 5 }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(5, ser[:order])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips bubble chart bubbleSize ref" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bubble,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1",
                                bubble_sizes: "Sheet1!$C$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal("Sheet1!$C$1", ser[:bubble_sizes])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart dropLines and hiLowLines" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     drop_lines: true, high_low_lines: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal({}, chart[:drop_lines])
    assert_equal({}, chart[:high_low_lines])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart hiLowLines with spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     high_low_lines: { line: { color: "CC0000", width: 0.5, dash: :dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    hl = chart[:high_low_lines]
    assert_equal({ line: { color: { rgb: "CC0000", transforms: [] }, width: 0.5, dash: :dot } }, hl)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart dropLines with spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     drop_lines: { line: { color: "0000FF", width: 1.0, dash: :system_dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    dl = chart[:drop_lines]
    assert_equal({ line: { color: { rgb: "0000FF", transforms: [] }, width: 1.0, dash: :system_dot } }, dl)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips serLines boolean" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     grouping: "stacked",
                     series: [{ values: "Sheet1!$A$1" }],
                     series_lines: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal({}, chart[:series_lines])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips serLines with spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     grouping: "stacked",
                     series: [{ values: "Sheet1!$A$1" }],
                     series_lines: { line: { color: "999999", width: 0.75, dash: :large_dash } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    sl = chart[:series_lines]
    assert_equal({ line: { color: { rgb: "999999", transforms: [] }, width: 0.75, dash: :large_dash } }, sl)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips bandFmts with fill_color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     band_formats: [{ index: 0, fill: { color: "FF0000" } },
                                    { index: 1, fill: { color: "00FF00" } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    bf = chart[:band_formats]
    assert_not_nil(bf)
    assert_equal(2, bf.size)
    assert_equal(0, bf[0][:index])
    assert_equal("FF0000", bf[0][:fill][:color][:rgb])
    assert_equal(1, bf[1][:index])
    assert_equal("00FF00", bf[1][:fill][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips bandFmt with line styling" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :surface,
                     series: [{ values: "Sheet1!$A$1" }],
                     band_formats: [{ index: 0, fill: { color: "AABBCC" }, line: { color: "112233", width: 2.0, dash: :dash } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    bf = chart[:band_formats]
    assert_not_nil(bf)
    assert_equal(1, bf.size)
    assert_equal(0, bf[0][:index])
    assert_equal("AABBCC", bf[0][:fill][:color][:rgb])
    assert_equal("112233", bf[0][:line][:color][:rgb])
    assert_equal(2.0, bf[0][:line][:width])
    assert_equal(:dash, bf[0][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips ofPieChart with splitType and secondPieSize" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:of_pie, chart[:type])
    assert_equal(:bar, chart[:of_pie_type])
    assert_equal(:position, chart[:split_type])
    assert_equal(3.0, chart[:split_position])
    assert_equal(75, chart[:second_pie_size])
    assert_equal(100, chart[:gap_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips ofPieChart with custSplit" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:of_pie, chart[:type])
    assert_equal(:pie, chart[:of_pie_type])
    assert_equal(:custom, chart[:split_type])
    assert_equal([1, 3], chart[:custom_split])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart upDownBars with gapWidth" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { gap_width: 200 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_not_nil(chart[:up_down_bars])
    assert_equal(200, chart[:up_down_bars][:gap_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart upDownBars with up_bars and down_bars spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { gap_width: 100, up_bars: { fill: { color: "00FF00" }, line: { color: "008000", width: 1.0 } }, down_bars: { fill: { color: "FF0000" }, line: { color: "800000", width: 0.5 } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    udb = chart[:up_down_bars]
    assert_equal(100, udb[:gap_width])
    assert_equal("00FF00", udb[:up_bars][:fill][:color][:rgb])
    assert_equal("008000", udb[:up_bars][:line][:color][:rgb])
    assert_in_delta(1.0, udb[:up_bars][:line][:width])
    assert_equal("FF0000", udb[:down_bars][:fill][:color][:rgb])
    assert_equal("800000", udb[:down_bars][:line][:color][:rgb])
    assert_in_delta(0.5, udb[:down_bars][:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips tickLblSkip and tickMarkSkip on cat axis" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { tick_label_skip: 2, tick_mark_skip: 3 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(2, chart[:category_axis][:tick_label_skip])
    assert_equal(3, chart[:category_axis][:tick_mark_skip])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips lblOffset and noMultiLvlLbl on cat axis" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { label_offset: 50, no_multi_level_labels: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(50, chart[:category_axis][:label_offset])
    assert_equal(true, chart[:category_axis][:no_multi_level_labels])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips auto and lblAlgn on cat axis" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     category_axis: { auto: true, label_alignment: "ctr" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:category_axis][:auto])
    assert_equal(:center, chart[:category_axis][:label_alignment])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dispUnits builtInUnit on val axis" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { display_units: "thousands" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal({ built_in_unit: :thousands }, chart[:value_axis][:display_units])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dispUnitsLbl spPr and txPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     value_axis: { display_units: { built_in_unit: "thousands", label: { fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5, dash: :dash }, font: { size: 10, bold: true, color: "FF0000" } } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    du = chart[:value_axis][:display_units]
    lbl = du[:label]
    assert_not_nil(lbl)
    assert_equal("FFFF00", lbl[:fill][:color][:rgb])
    assert_equal("0000FF", lbl[:line][:color][:rgb])
    assert_equal(:dash, lbl[:line][:dash])
    assert_equal(10, lbl[:font][:size])
    assert_equal(true, lbl[:font][:bold])
    assert_equal("FF0000", lbl[:font][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series data_points" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.set_cell("A3", 30)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$3",
                                data_points: [{ index: 0, fill: { color: "FF0000" } },
                                              { index: 1, fill: { color: "00FF00" } },
                                              { index: 2, fill: { color: "0000FF" } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_not_nil(ser[:data_points])
    assert_equal(3, ser[:data_points].size)
    assert_equal(0, ser[:data_points][0][:index])
    assert_equal("FF0000", ser[:data_points][0][:fill][:color][:rgb])
    assert_equal(1, ser[:data_points][1][:index])
    assert_equal("00FF00", ser[:data_points][1][:fill][:color][:rgb])
    assert_equal(2, ser[:data_points][2][:index])
    assert_equal("0000FF", ser[:data_points][2][:fill][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart data_point line_color and line_width" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, fill: { color: "FF0000" }, line: { color: "000000", width: 2 } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    dp = ser[:data_points][0]
    assert_equal(0, dp[:index])
    assert_equal("FF0000", dp[:fill][:color][:rgb])
    assert_equal("000000", dp[:line][:color][:rgb])
    assert_equal(2.0, dp[:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series trendline" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                trendlines: { type: "poly", order: 3,
                                              forward: 2.5, backward: 1.0,
                                              intercept: 0.5,
                                              display_r_squared: true, display_equation: false,
                                              name: "MyTrend" } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    tl = ser[:trendlines].first
    assert_not_nil(tl)
    assert_equal(:polynomial, tl[:type])
    assert_equal(3, tl[:order])
    assert_in_delta(2.5, tl[:forward])
    assert_in_delta(1.0, tl[:backward])
    assert_in_delta(0.5, tl[:intercept])
    assert_equal(true, tl[:display_r_squared])
    assert_equal(false, tl[:display_equation])
    assert_equal("MyTrend", tl[:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series trendline spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.set_cell("A2", 2)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                trendlines: { type: "linear", line: { color: "FF0000", width: 2.0, dash: :dash } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    tl = ser[:trendlines].first
    assert_not_nil(tl)
    assert_equal(:linear, tl[:type])
    assert_equal("FF0000", tl[:line][:color][:rgb])
    assert_in_delta(2.0, tl[:line][:width])
    assert_equal(:dash, tl[:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips trendlineLbl numFmt" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear", display_equation: true,
                                              label: { number_format: "0.00%" } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    tl = chart[:series][0][:trendlines].first
    assert_not_nil(tl[:label])
    assert_equal({ format_code: "0.00%", source_linked: false }, tl[:label][:number_format])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips trendlineLbl spPr and txPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear", display_equation: true, label: { number_format: "0.00%", fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5, dash: :dash }, font: { size: 10, bold: true, color: "FF0000" } } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    tl = chart[:series][0][:trendlines].first
    lbl = tl[:label]
    assert_not_nil(lbl)
    assert_equal("FFFF00", lbl[:fill][:color][:rgb])
    assert_equal("0000FF", lbl[:line][:color][:rgb])
    assert_equal(:dash, lbl[:line][:dash])
    assert_equal(10, lbl[:font][:size])
    assert_equal(true, lbl[:font][:bold])
    assert_equal("FF0000", lbl[:font][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips multiple trendlines via trendlines array" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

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
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(2, ser[:trendlines].size)
    assert_equal(:linear, ser[:trendlines][0][:type])
    assert_equal("Linear", ser[:trendlines][0][:name])
    assert_equal(:polynomial, ser[:trendlines][1][:type])
    assert_equal("Quadratic", ser[:trendlines][1][:name])
    assert_equal(2, ser[:trendlines][1][:order])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape inner shadow" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "InnerShadow",
                     inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 5_400_000, color: "FF0000" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    is = shapes[0][:inner_shadow]
    assert_not_nil(is)
    assert_equal(63_500, is[:blur_rad])
    assert_equal(25_400, is[:dist])
    assert_equal(5_400_000, is[:dir])
    assert_equal("FF0000", is[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape with both outer and inner shadow" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "BothShadows",
                     outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" },
                     inner_shadow: { blur_rad: 63_500, dist: 25_400, dir: 5_400_000, color: "FF0000" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    os = shapes[0][:outer_shadow]
    assert_not_nil(os)
    assert_equal(50_800, os[:blur_rad])
    is = shapes[0][:inner_shadow]
    assert_not_nil(is)
    assert_equal(63_500, is[:blur_rad])
    assert_equal("FF0000", is[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape glow effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Glow",
                     glow: { rad: 101_600, color: "FF0000" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    gl = shapes[0][:glow]
    assert_not_nil(gl)
    assert_equal(101_600, gl[:rad])
    assert_equal("FF0000", gl[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape soft edge effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "SoftEdge",
                     soft_edge: { rad: 63_500 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    se = shapes[0][:soft_edge]
    assert_not_nil(se)
    assert_equal(63_500, se[:rad])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape reflection effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Reflect",
                     reflection: { blur_rad: 6_350, st_a: 52_000, end_a: 300, dist: 0, dir: 5_400_000,
                                   sy: -100_000, algn: "bl", rot_with_shape: false })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    rf = shapes[0][:reflection]
    assert_not_nil(rf)
    assert_equal(6_350, rf[:blur_rad])
    assert_equal(52_000, rf[:st_a])
    assert_equal(300, rf[:end_a])
    assert_equal(0, rf[:dist])
    assert_equal(5_400_000, rf[:dir])
    assert_equal(-100_000, rf[:sy])
    assert_equal("bl", rf[:algn])
    assert_equal(false, rf[:rot_with_shape])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape blur effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Blur",
                     blur: { rad: 50_800, grow: false })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bl = shapes[0][:blur]
    assert_not_nil(bl)
    assert_equal(50_800, bl[:rad])
    assert_equal(false, bl[:grow])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title with font formatting" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :bar,
                     title: { text: "My Chart", font: { bold: true, italic: true, size: 14, color: "FF0000", name: "Arial" } },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("My Chart", chart[:title][:text])
    tf = chart[:title][:font]
    assert_not_nil(tf)
    assert_equal(true, tf[:bold])
    assert_equal(true, tf[:italic])
    assert_equal(14, tf[:size])
    assert_equal("FF0000", tf[:color][:rgb])
    assert_equal("Arial", tf[:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title without font returns nil title_font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.add_chart(type: :bar, title: "Plain Title", series: [{ values: "Sheet1!$A$1:$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("Plain Title", chart[:title][:text])
    assert_nil(chart[:title][:font])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series line cap and join" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                line: { color: "FF0000", width: 2, cap: :round, join: :round } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(:round, ser[:line][:cap])
    assert_equal(:round, ser[:line][:join])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                line: { color: "FF0000", dash: :large_dash } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(:large_dash, ser[:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart series no_fill and no_line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :scatter,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                fill: { none: true },
                                line: { none: true } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ser = chart[:series].first
    assert_equal(true, ser[:fill][:none])
    assert_equal(true, ser[:line][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips per-series smooth" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-roundtrip", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2", smooth: true },
                              { values: "Sheet1!$A$1:$A$2", smooth: false }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:series][0][:smooth])
    assert_equal(false, chart[:series][1][:smooth])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run strikethrough" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Struck",
                     text_font: { strike: "sngStrike" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("sngStrike", tf[:strike])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run underline" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Underlined",
                     text_font: { underline: "sng" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("sng", tf[:underline])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run baseline" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Super",
                     text_font: { baseline: 30_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(30_000, tf[:baseline])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run spacing" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Spaced",
                     text_font: { spacing: 200 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(200, tf[:spacing])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run cap" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "AllCaps",
                     text_font: { cap: "all" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("all", tf[:cap])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text paragraph alignment" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Centered",
                     text_align: "ctr")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("ctr", shapes[0][:text_align])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font_align" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "FontAlign",
                     text_font_align: "b")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("b", shapes[0][:text_font_align])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_def_tab_sz" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Tabs",
                     text_def_tab_sz: 914_400)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(914_400, shapes[0][:text_def_tab_sz])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text run language" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Hello",
                     text_font: { lang: "en-US" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("en-US", tf[:lang])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text vertical direction" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Vertical",
                     text_vertical: "vert")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("vert", shapes[0][:text_vertical])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text inset margins" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Padded",
                     text_insets: { left: 91_440, top: 45_720, right: 91_440, bottom: 45_720 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ins = shapes[0][:text_insets]
    assert_not_nil(ins)
    assert_equal(91_440, ins[:left])
    assert_equal(45_720, ins[:top])
    assert_equal(91_440, ins[:right])
    assert_equal(45_720, ins[:bottom])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text East Asian font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "CJK",
                     text_font: { ea_font: "MS Gothic" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("MS Gothic", tf[:ea_font])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font cs_font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Complex",
                     text_font: { cs_font: "Arabic Typesetting" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("Arabic Typesetting", tf[:cs_font])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font sym_font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Symbols",
                     text_font: { sym_font: "Wingdings" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("Wingdings", tf[:sym_font])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font text outline" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Outline",
                     text_font: { line_color: "FF0000", line_width: 12_700 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("FF0000", tf[:line_color])
    assert_equal(12_700, tf[:line_width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font u_fill_tx" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "UFT",
                     text_font: { underline: "sng", u_fill_tx: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_equal(true, tf[:u_fill_tx])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font u_ln_tx" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "ULT",
                     text_font: { underline: "sng", u_ln_tx: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_equal(true, tf[:u_ln_tx])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font outer_shadow effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Shadow",
                     text_font: { bold: true, outer_shadow: { blur_rad: 50_800, dist: 38_100, dir: 2_700_000, color: "000000" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_equal(true, tf[:bold])
    os = tf[:outer_shadow]
    assert_not_nil(os)
    assert_equal(50_800, os[:blur_rad])
    assert_equal(38_100, os[:dist])
    assert_equal(2_700_000, os[:dir])
    assert_equal("000000", os[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font glow effect" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Glow",
                     text_font: { glow: { rad: 101_600, color: "FF0000" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    gl = tf[:glow]
    assert_not_nil(gl)
    assert_equal(101_600, gl[:rad])
    assert_equal("FF0000", gl[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font highlight" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Highlighted",
                     text_font: { highlight: "FFFF00" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("FFFF00", tf[:highlight])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_rot" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Rotated",
                     text_rot: 2_700_000)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(2_700_000, shapes[0][:text_rot])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_indent" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Indented",
                     text_indent: { left: 457_200, right: 228_600, indent: -114_300 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ti = shapes[0][:text_indent]
    assert_not_nil(ti)
    assert_equal(457_200, ti[:left])
    assert_equal(228_600, ti[:right])
    assert_equal(-114_300, ti[:indent])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font kern" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Kerned",
                     text_font: { kern: 1200 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(1200, tf[:kern])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_anchor_ctr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Centered",
                     text_anchor_ctr: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_anchor_ctr])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spacing" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Spaced",
                     text_spacing: { before: 600, after: 400 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ts = shapes[0][:text_spacing]
    assert_not_nil(ts)
    assert_equal(600, ts[:before])
    assert_equal(400, ts[:after])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spacing line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "LineSpaced",
                     text_spacing: { line: 1200 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ts = shapes[0][:text_spacing]
    assert_not_nil(ts)
    assert_equal(1200, ts[:line])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spacing line_pct" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "PctLine",
                     text_spacing: { line_pct: 150_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ts = shapes[0][:text_spacing]
    assert_not_nil(ts)
    assert_equal(150_000, ts[:line_pct])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spacing before_pct and after_pct" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "PctSpacing",
                     text_spacing: { before_pct: 50_000, after_pct: 100_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    ts = shapes[0][:text_spacing]
    assert_not_nil(ts)
    assert_equal(50_000, ts[:before_pct])
    assert_equal(100_000, ts[:after_pct])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_horz_overflow" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Overflow",
                     text_horz_overflow: "overflow")
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal("overflow", shapes[0][:text_horz_overflow])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_num_col" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Columns",
                     text_num_col: 2)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(2, shapes[0][:text_num_col])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spc_col" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "ColSpacing",
                     text_spc_col: 457_200)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(457_200, shapes[0][:text_spc_col])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_rtl_col" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "RTL", text_rtl_col: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_rtl_col])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_from_word_art" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "WA", text_from_word_art: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_from_word_art])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_upright" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Up", text_upright: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_upright])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_compat_ln_spc" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Compat", text_compat_ln_spc: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_compat_ln_spc])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_spc_first_last_para" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "First",
                     text_spc_first_last_para: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_spc_first_last_para])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_rtl" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "RTL",
                     text_rtl: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_rtl])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_ea_ln_brk" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "EA", text_ea_ln_brk: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_ea_ln_brk])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_latin_ln_brk" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Latin", text_latin_ln_brk: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_latin_ln_brk])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_hanging_punct" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Hang", text_hanging_punct: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_hanging_punct])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_tab_stops" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Tabs",
                     text_tab_stops: [{ pos: 914_400, align: "l" }, { pos: 1_828_800, align: "r" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tabs = shapes[0][:text_tab_stops]
    assert_not_nil(tabs)
    assert_equal(2, tabs.size)
    assert_equal(914_400, tabs[0][:pos])
    assert_equal("l", tabs[0][:align])
    assert_equal(1_828_800, tabs[1][:pos])
    assert_equal("r", tabs[1][:align])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet none" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "NoBullet",
                     text_bullet: { type: "none" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal("none", bu[:type])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet char" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Bullet",
                     text_bullet: { type: "char", char: "\u2022" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal("char", bu[:type])
    assert_equal("\u2022", bu[:char])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet auto" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Numbered",
                     text_bullet: { type: "auto", auto_type: "arabicPeriod", start_at: 5 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal("auto", bu[:type])
    assert_equal("arabicPeriod", bu[:auto_type])
    assert_equal(5, bu[:start_at])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_level" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Level2",
                     text_level: 2)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(2, shapes[0][:text_level])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "FontBullet",
                     text_bullet: { type: "char", char: "\u2022", font: "Wingdings" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal("char", bu[:type])
    assert_equal("Wingdings", bu[:font])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet size_pts" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "BigBullet",
                     text_bullet: { type: "char", char: "-", size_pts: 1400 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal(1400, bu[:size_pts])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet size_pct" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "PctBullet",
                     text_bullet: { type: "char", char: "-", size_pct: 150_000 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal(150_000, bu[:size_pct])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_bullet color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "ColorBullet",
                     text_bullet: { type: "char", char: "-", color: "FF0000" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    bu = shapes[0][:text_bullet]
    assert_not_nil(bu)
    assert_equal("FF0000", bu[:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_force_aa" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "AA", text_force_aa: true)
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal(true, shapes[0][:text_force_aa])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_warp" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Warped",
                     text_warp: { preset: "textWave1" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tw = shapes[0][:text_warp]
    assert_not_nil(tw)
    assert_equal("textWave1", tw[:preset])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font no_proof" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "NP",
                     text_font: { no_proof: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:no_proof])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font normalize_h" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "NH",
                     text_font: { normalize_h: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:normalize_h])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font kumimoji" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "KM",
                     text_font: { kumimoji: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:kumimoji])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font dirty" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "D",
                     text_font: { dirty: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:dirty])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font smt_clean" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "SC",
                     text_font: { smt_clean: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal(true, tf[:smt_clean])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font bmk" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "BM",
                     text_font: { bmk: "bookmark1" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("bookmark1", tf[:bmk])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_end_para_rpr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "EPR",
                     text_end_para_rpr: { lang: "en-US", size: 1100, dirty: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    epr = shapes[0][:text_end_para_rpr]
    assert_not_nil(epr)
    assert_equal("en-US", epr[:lang])
    assert_equal(1100, epr[:size])
    assert_equal(true, epr[:dirty])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_end_para_rpr with font children" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "EPR2",
                     text_end_para_rpr: { lang: "en-US", bold: true, name: "Arial" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    epr = shapes[0][:text_end_para_rpr]
    assert_not_nil(epr)
    assert_equal("en-US", epr[:lang])
    assert_equal(true, epr[:bold])
    assert_equal("Arial", epr[:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_def_rpr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "DR",
                     text_def_rpr: { lang: "en-US", size: 1100, bold: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    dr = shapes[0][:text_def_rpr]
    assert_not_nil(dr)
    assert_equal("en-US", dr[:lang])
    assert_equal(1100, dr[:size])
    assert_equal(true, dr[:bold])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_paragraphs with multiple paragraphs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text_paragraphs: [
                       { text: "First", font: { bold: true }, align: "ctr" },
                       { text: "Second", font: { italic: true } }
                     ])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    shape = shapes[0]

    # Backward compat: flat text is joined with newlines
    assert_equal("First\nSecond", shape[:text])

    # text_paragraphs array present for multi-paragraph
    paras = shape[:text_paragraphs]
    assert_not_nil(paras)
    assert_equal(2, paras.size)

    assert_equal("First", paras[0][:text])
    assert_equal(true, paras[0][:font][:bold])
    assert_equal("ctr", paras[0][:align])

    assert_equal("Second", paras[1][:text])
    assert_equal(true, paras[1][:font][:italic])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips single paragraph without text_paragraphs key" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Solo",
                     text_font: { bold: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    shape = shapes[0]
    assert_equal("Solo", shape[:text])
    assert_equal(true, shape[:text_font][:bold])
    assert_nil(shape[:text_paragraphs])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips paragraph with multiple runs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text_paragraphs: [
                       { runs: [
                         { text: "Bold", font: { bold: true } },
                         { text: " Italic", font: { italic: true } }
                       ] }
                     ])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    shape = shapes[0]

    # Backward compat: text is concatenation of runs
    assert_equal("Bold Italic", shape[:text])
    assert_equal(true, shape[:text_font][:italic])

    # The runs of the one paragraph are kept too
    runs = [{ text: "Bold", font: { bold: true } }, { text: " Italic", font: { italic: true } }]
    assert_equal([runs], shape[:text_paragraphs].map { |paragraph| paragraph[:runs] })
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips multiple paragraphs with multiple runs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text_paragraphs: [
                       { runs: [
                         { text: "Hello", font: { bold: true } },
                         { text: " World" }
                       ] },
                       { text: "Second" }
                     ])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    shape = shapes[0]

    assert_equal("Hello World\nSecond", shape[:text])

    paras = shape[:text_paragraphs]
    assert_not_nil(paras)
    assert_equal(2, paras.size)

    # First paragraph has multiple runs
    assert_equal("Hello World", paras[0][:text])
    runs = paras[0][:runs]
    assert_not_nil(runs)
    assert_equal(2, runs.size)
    assert_equal("Hello", runs[0][:text])
    assert_equal(true, runs[0][:font][:bold])
    assert_equal(" World", runs[1][:text])

    # Second has single run, no :runs key
    assert_equal("Second", paras[1][:text])
    assert_nil(paras[1][:runs])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips shape text_font alt_lang" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "test")
    writer.add_shape(preset: "rect", text: "Alt",
                     text_font: { lang: "en-US", alt_lang: "ja-JP" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    tf = shapes[0][:text_font]
    assert_not_nil(tf)
    assert_equal("en-US", tf[:lang])
    assert_equal("ja-JP", tf[:alt_lang])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis label rotation" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { label_rotation: -45 },
                     value_axis: { label_rotation: -90 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(-45, charts[0][:category_axis][:label_rotation])
    assert_equal(-90, charts[0][:value_axis][:label_rotation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart plot area line color and width" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { line: { color: "0000FF", width: 1 } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("0000FF", charts[0][:plot_area][:line][:color][:rgb])
    assert_equal(1.0, charts[0][:plot_area][:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart plot area line dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { line: { color: "0000FF", dash: :dash_dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:dash_dot, charts[0][:plot_area][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips plot area noFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { fill: { none: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(true, charts[0][:plot_area][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis line color and width" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { line: { color: "FF0000", width: 2 } },
                     value_axis: { line: { color: "00FF00", width: 1 } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("FF0000", charts[0][:category_axis][:line][:color][:rgb])
    assert_equal(2.0, charts[0][:category_axis][:line][:width])
    assert_equal("00FF00", charts[0][:value_axis][:line][:color][:rgb])
    assert_equal(1.0, charts[0][:value_axis][:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart axis line dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { line: { color: "FF0000", dash: :dot } },
                     value_axis: { line: { color: "00FF00", dash: :dash_dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:dot, charts[0][:category_axis][:line][:dash])
    assert_equal(:dash_dot, charts[0][:value_axis][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { fill: { color: "F0F0F0" } },
                     value_axis: { fill: { color: "E0E0E0" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("F0F0F0", charts[0][:category_axis][:fill][:color][:rgb])
    assert_equal("E0E0E0", charts[0][:value_axis][:fill][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis noFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { fill: { none: true } },
                     value_axis: { fill: { none: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(true, charts[0][:category_axis][:fill][:none])
    assert_equal(true, charts[0][:value_axis][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips plot area manual layout" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     plot_area: { layout: { target: "inner", x: 0.1, y: 0.2, width: 0.7, height: 0.6 } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    layout = charts[0][:plot_area][:layout]
    assert_not_nil(layout)
    assert_equal(:inner, layout[:target])
    assert_in_delta(0.1, layout[:x], 0.001)
    assert_in_delta(0.2, layout[:y], 0.001)
    assert_in_delta(0.7, layout[:width], 0.001)
    assert_in_delta(0.6, layout[:height], 0.001)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips legend entry font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     legend: { position: "r", entries: [{ index: 0, font: { size: 14, bold: true, name: "Arial" } }] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    entries = charts[0][:legend][:entries]
    assert_equal(1, entries.size)
    assert_equal(0, entries[0][:index])
    assert_equal(14, entries[0][:font][:size])
    assert_equal(true, entries[0][:font][:bold])
    assert_equal("Arial", entries[0][:font][:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips per-point data labels" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.set_cell("B2", 20)
    writer.add_chart(type: :pie,
                     series: [{ categories: "Sheet1!A1:A2", values: "Sheet1!B1:B2" }],
                     data_labels: { show_value: true, labels: [{ index: 0, show_percent: true, position: "bestFit" },
                                                               { index: 1, show_category_name: true }] })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    dl = charts[0][:data_labels]
    assert_equal(true, dl[:show_value])
    assert_equal(2, dl[:labels].size)
    assert_equal(0, dl[:labels][0][:index])
    assert_equal(true, dl[:labels][0][:show_percent])
    assert_equal(:best_fit, dl[:labels][0][:position])
    assert_equal(1, dl[:labels][1][:index])
    assert_equal(true, dl[:labels][1][:show_category_name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart wall and floor" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     view_3d: { rotation_x: 15, rotation_y: 20 },
                     floor: { fill: { color: "FF0000" } },
                     back_wall: { fill: { color: "00FF00" }, line: { color: "0000FF", width: 1 } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal("FF0000", charts[0][:floor][:fill][:color][:rgb])
    assert_equal("00FF00", charts[0][:back_wall][:fill][:color][:rgb])
    assert_equal("0000FF", charts[0][:back_wall][:line][:color][:rgb])
    assert_equal(1.0, charts[0][:back_wall][:line][:width])
    assert_nil(charts[0][:side_wall])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips schemeClr for shape fill and line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.add_shape(fill_color: { scheme: "accent1" }, line_color: { scheme: "dk1" })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    shapes = reader.shapes
    assert_equal(1, shapes.size)
    assert_equal({ scheme: "accent1" }, shapes[0][:fill_color])
    assert_equal({ scheme: "dk1" }, shapes[0][:line_color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips schemeClr for chart series fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1", fill: { color: { scheme: :accent2 } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal({ scheme: :accent2, transforms: [] }, charts[0][:series][0][:fill][:color])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart legend font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     legend: { position: "b", font: { size: 12, bold: true, color: "FF0000", name: "Calibri" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    legend = charts[0][:legend]
    assert_equal(:bottom, legend[:position])
    assert_equal(12.0, legend[:font][:size])
    assert_equal(true, legend[:font][:bold])
    assert_equal("FF0000", legend[:font][:color][:rgb])
    assert_equal("Calibri", legend[:font][:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dateAx with time units" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "2024-01-01")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :line,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { type: :date, base_time_unit: "months", major_time_unit: "months", major_unit: 1 })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(:date, charts[0][:category_axis][:type])
    assert_equal(:months, charts[0][:category_axis][:base_time_unit])
    assert_equal(:months, charts[0][:category_axis][:major_time_unit])
    assert_equal(1.0, charts[0][:category_axis][:major_unit])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips numCache and strCache for chart refs" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Q1")
    writer.set_cell("A2", "Q2")
    writer.set_cell("B1", 100)
    writer.set_cell("B2", 200)
    writer.set_cell("C1", "Revenue")
    writer.add_chart(type: :bar, series: [
                       { name: "Sheet1!$C$1", categories: "Sheet1!$A$1:$A$2", values: "Sheet1!$B$1:$B$2" }
                     ])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    ser = charts[0][:series][0]
    assert_equal(%w[Q1 Q2], ser[:categories_cache])
    assert_equal([100, 200], ser[:values_cache])
    assert_equal(["Revenue"], ser[:name_cache])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips category_ref_type for scatter chart numRef" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1.0)
    writer.set_cell("A2", 2.0)
    writer.set_cell("B1", 10)
    writer.set_cell("B2", 20)
    writer.add_chart(type: :scatter, series: [
                       { categories: "Sheet1!$A$1:$A$2", values: "Sheet1!$B$1:$B$2" }
                     ])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    ser = charts[0][:series][0]
    assert_equal(:number, ser[:category_ref_type])
    assert_equal(["1.0", "2.0"], ser[:categories_cache])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips legend fill and line color" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     legend: { position: "b", fill: { color: "FFFF00" }, line: { color: "0000FF", width: 1.5 } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:bottom, charts[0][:legend][:position])
    assert_equal("FFFF00", charts[0][:legend][:fill][:color][:rgb])
    assert_equal("0000FF", charts[0][:legend][:line][:color][:rgb])
    assert_in_delta(1.5, charts[0][:legend][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dTable spPr and font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     data_table: { show_keys: true, fill: { color: "DDDDDD" }, line: { color: "111111", width: 0.5 }, font: { size: 10, bold: true, name: "Calibri" } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dt = charts[0][:data_table]
    assert_equal(true, dt[:show_keys])
    assert_equal("DDDDDD", dt[:fill][:color][:rgb])
    assert_equal("111111", dt[:line][:color][:rgb])
    assert_in_delta(0.5, dt[:line][:width], 0.01)
    assert_equal(10.0, dt[:font][:size])
    assert_equal(true, dt[:font][:bold])
    assert_equal("Calibri", dt[:font][:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbls numFmt font and spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 50)
    writer.add_chart(type: :bar,
                     data_labels: { show_value: true, number_format: { format_code: "0.00%", source_linked: true }, fill: { color: "EEEEFF" }, line: { color: "444444" }, font: { size: 11, bold: true, name: "Verdana" } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    assert_equal(true, dl[:show_value])
    assert_equal("0.00%", dl[:number_format][:format_code])
    assert_equal(true, dl[:number_format][:source_linked])
    assert_equal("EEEEFF", dl[:fill][:color][:rgb])
    assert_equal("444444", dl[:line][:color][:rgb])
    assert_equal(11.0, dl[:font][:size])
    assert_equal(true, dl[:font][:bold])
    assert_equal("Verdana", dl[:font][:name])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis title with font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Cats", font: { bold: true, size: 14, name: "Calibri" } } },
                     value_axis: { title: { text: "Vals", font: { italic: true, color: "00FF00" } } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal("Cats", charts[0][:category_axis][:title][:text])
    assert_equal(true, charts[0][:category_axis][:title][:font][:bold])
    assert_equal(14, charts[0][:category_axis][:title][:font][:size])
    assert_equal("Calibri", charts[0][:category_axis][:title][:font][:name])
    assert_equal("Vals", charts[0][:value_axis][:title][:text])
    assert_equal(true, charts[0][:value_axis][:title][:font][:italic])
    assert_equal("00FF00", charts[0][:value_axis][:title][:font][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title spPr" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Revenue", fill: { color: "FFEECC" }, line: { color: "CC6600", width: 0.5 } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal("Revenue", charts[0][:title][:text])
    assert_equal("FFEECC", charts[0][:title][:fill][:color][:rgb])
    assert_equal("CC6600", charts[0][:title][:line][:color][:rgb])
    assert_in_delta(0.5, charts[0][:title][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Revenue", fill: { none: true } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal("Revenue", charts[0][:title][:text])
    assert_equal(true, charts[0][:title][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title styling from flat parameters" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Flat Title", font: { bold: true, size: 14, color: "FF0000", name: "Arial" }, fill: { color: "FFFF00" }, line: { color: "000000", width: 1.0, dash: :dash } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("Flat Title", chart[:title][:text])
    assert_equal(true, chart[:title][:font][:bold])
    assert_equal(14, chart[:title][:font][:size])
    assert_equal("FF0000", chart[:title][:font][:color][:rgb])
    assert_equal("Arial", chart[:title][:font][:name])
    assert_equal("FFFF00", chart[:title][:fill][:color][:rgb])
    assert_equal("000000", chart[:title][:line][:color][:rgb])
    assert_in_delta(1.0, chart[:title][:line][:width], 0.01)
    assert_equal(:dash, chart[:title][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, fill: { none: true } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(1, dp.size)
    assert_equal(0, dp[0][:index])
    assert_equal(true, dp[0][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips wall no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     floor: { fill: { none: true } },
                     side_wall: { fill: { none: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(true, charts[0][:floor][:fill][:none])
    assert_equal(true, charts[0][:side_wall][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips up/down bars no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :stock,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { up_bars: { fill: { none: true } }, down_bars: { fill: { none: true } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    udb = charts[0][:up_down_bars]
    assert_equal(true, udb[:up_bars][:fill][:none])
    assert_equal(true, udb[:down_bars][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data labels no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, fill: { none: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(true, charts[0][:data_labels][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips legend line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     legend: { position: "r", line: { color: "000000", dash: :dash } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:dash, charts[0][:legend][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data table line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_table: { show_keys: true, line: { color: "999999", dash: :dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:dot, charts[0][:data_table][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data labels line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, line: { color: "333333", dash: :large_dash } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:large_dash, charts[0][:data_labels][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, line: { color: "FF0000", dash: :dash_dot } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(:dash_dot, dp[0][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point no_line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, fill: { color: "FF0000" }, line: { none: true } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(true, dp[0][:line][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point marker symbol and size" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0, marker: { symbol: "diamond", size: 8 } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(:diamond, dp[0][:marker][:symbol])
    assert_equal(8, dp[0][:marker][:size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point marker fill and line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0,
                                                marker: { symbol: "square", size: 6, fill: { color: "00FF00" }, line: { color: "0000FF", width: 1.5 } } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal("00FF00", dp[0][:marker][:fill][:color][:rgb])
    assert_equal("0000FF", dp[0][:marker][:line][:color][:rgb])
    assert_in_delta(1.5, dp[0][:marker][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point marker noFill and noLine" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0,
                                                marker: { symbol: "circle", fill: { none: true }, line: { none: true } } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(true, dp[0][:marker][:fill][:none])
    assert_equal(true, dp[0][:marker][:line][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point marker line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :line,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 0,
                                                marker: { symbol: "triangle", line: { color: "FF0000", dash: :dash } } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(:dash, dp[0][:marker][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point invertIfNegative" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", -5)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1:$A$2",
                                data_points: [{ index: 1, invert_if_negative: true, fill: { color: "FF0000" } }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(true, dp[0][:invert_if_negative])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips data point bubble3D" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("B1", 20)
    writer.set_cell("C1", 5)
    writer.add_chart(type: :bubble,
                     series: [{ categories: "Sheet1!$A$1", values: "Sheet1!$B$1",
                                bubble_sizes: "Sheet1!$C$1",
                                data_points: [{ index: 0, bubble_3d: true }] }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dp = charts[0][:series][0][:data_points]
    assert_equal(true, dp[0][:bubble_3d])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl custom text" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0, text: "Custom" }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    assert_equal("Custom", dl[:labels][0][:text])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl delete" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 1, delete: true }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    assert_equal(true, dl[:labels][0][:delete])
    assert_equal(1, dl[:labels][0][:index])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl numFmt" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0,
                                               number_format: { format_code: "0.00%", source_linked: true } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    lbl = dl[:labels][0]
    assert_equal(0, lbl[:index])
    assert_equal("0.00%", lbl[:number_format][:format_code])
    assert_equal(true, lbl[:number_format][:source_linked])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl separator" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0, separator: " - " }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    lbl = dl[:labels][0]
    assert_equal(0, lbl[:index])
    assert_equal(" - ", lbl[:separator])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl spPr fill and line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true, labels: [{ index: 0,
                                                                 fill: { color: "AABB00" },
                                                                 line: { color: "112233", width: 1.5 } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    lbl = dl[:labels][0]
    assert_equal(0, lbl[:index])
    assert_equal("AABB00", lbl[:fill][:color][:rgb])
    assert_equal("112233", lbl[:line][:color][:rgb])
    assert_equal(1.5, lbl[:line][:width])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl font" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 10)
    writer.set_cell("A2", 20)
    writer.add_chart(type: :pie,
                     data_labels: { show_value: true,
                                    labels: [{ index: 0,
                                               font: { size: 14, bold: true, color: "FF0000" } }] },
                     series: [{ values: "Sheet1!$A$1:$A$2" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    dl = charts[0][:data_labels]
    lbl = dl[:labels][0]
    assert_equal(0, lbl[:index])
    assert_equal(14, lbl[:font][:size])
    assert_equal(true, lbl[:font][:bold])
    assert_equal("FF0000", lbl[:font][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips up/down bars line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :stock,
                     series: [{ values: "Sheet1!$A$1" }],
                     up_down_bars: { up_bars: { line: { color: "00FF00", dash: :dot } }, down_bars: { line: { color: "FF0000", dash: :dash } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    udb = charts[0][:up_down_bars]
    assert_equal(:dot, udb[:up_bars][:line][:dash])
    assert_equal(:dash, udb[:down_bars][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips wall line_dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     floor: { line: { color: "000000", dash: :system_dot } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(:system_dot, charts[0][:floor][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart space spPr with chart_fill and chart_line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { fill: { color: "EEEEEE" }, line: { color: "333333", width: 1.0 } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("EEEEEE", chart[:chart_space][:fill][:color][:rgb])
    assert_equal("333333", chart[:chart_space][:line][:color][:rgb])
    assert_in_delta(1.0, chart[:chart_space][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart space line dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { line: { color: "333333", dash: :large_dash } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:large_dash, chart[:chart_space][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart space noFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { fill: { none: true } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(true, chart[:chart_space][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis title spPr with fill and line" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", fill: { color: "FFEECC" }, line: { color: "CC6600", width: 0.5 } } },
                     value_axis: { title: { text: "Value", fill: { color: "EEFFEE" }, line: { color: "006600", width: 1.0 } } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("Category", chart[:category_axis][:title][:text])
    assert_equal("FFEECC", chart[:category_axis][:title][:fill][:color][:rgb])
    assert_equal("CC6600", chart[:category_axis][:title][:line][:color][:rgb])
    assert_in_delta(0.5, chart[:category_axis][:title][:line][:width], 0.01)
    assert_equal("Value", chart[:value_axis][:title][:text])
    assert_equal("EEFFEE", chart[:value_axis][:title][:fill][:color][:rgb])
    assert_equal("006600", chart[:value_axis][:title][:line][:color][:rgb])
    assert_in_delta(1.0, chart[:value_axis][:title][:line][:width], 0.01)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips title line dash" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "My Chart", line: { color: "000000", dash: :dot } },
                     category_axis: { title: { text: "Category", line: { color: "FF0000", dash: :dash } } },
                     value_axis: { title: { text: "Value", line: { color: "00FF00", dash: :dash_dot } } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(:dot, chart[:title][:line][:dash])
    assert_equal(:dash, chart[:category_axis][:title][:line][:dash])
    assert_equal(:dash_dot, chart[:value_axis][:title][:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis title noFill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", "Cat")
    writer.set_cell("B1", 10)
    writer.add_chart(type: :bar,
                     series: [{ categories: "Sheet1!A1", values: "Sheet1!B1" }],
                     category_axis: { title: { text: "Category", fill: { none: true } } },
                     value_axis: { title: { text: "Value", fill: { none: true } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    charts = reader.charts
    assert_equal(1, charts.size)
    assert_equal(true, charts[0][:category_axis][:title][:fill][:none])
    assert_equal(true, charts[0][:value_axis][:title][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis title styling from flat parameters" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", font: { bold: true, size: 12, color: "0000FF" }, fill: { color: "EEEEFF" }, line: { color: "0000CC", width: 0.5, dash: :dot } } },
                     value_axis: { title: { text: "Value", font: { italic: true, size: 10 }, fill: { none: true } } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal("Category", chart[:category_axis][:title][:text])
    assert_equal(true, chart[:category_axis][:title][:font][:bold])
    assert_equal(12, chart[:category_axis][:title][:font][:size])
    assert_equal("0000FF", chart[:category_axis][:title][:font][:color][:rgb])
    assert_equal("EEEEFF", chart[:category_axis][:title][:fill][:color][:rgb])
    assert_equal("0000CC", chart[:category_axis][:title][:line][:color][:rgb])
    assert_in_delta(0.5, chart[:category_axis][:title][:line][:width], 0.01)
    assert_equal(:dot, chart[:category_axis][:title][:line][:dash])
    assert_equal("Value", chart[:value_axis][:title][:text])
    assert_equal(true, chart[:value_axis][:title][:font][:italic])
    assert_equal(10, chart[:value_axis][:title][:font][:size])
    assert_equal(true, chart[:value_axis][:title][:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips leader lines with spPr in data labels" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :pie,
                     series: [{ values: "Sheet1!$A$1" }],
                     data_labels: { show_value: true, show_leader_lines: true, leader_lines: { line: { color: "FF0000", width: 0.5, dash: :dash } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    dl = chart[:data_labels]
    assert_equal(true, dl[:show_leader_lines])
    ll = dl[:leader_lines]
    assert_not_nil(ll)
    assert_equal("FF0000", ll[:line][:color][:rgb])
    assert_in_delta(0.5, ll[:line][:width], 0.01)
    assert_equal(:dash, ll[:line][:dash])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips legend manual layout" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     legend: { position: "b", layout: { x: 0.1, y: 0.8, width: 0.8, height: 0.15 } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    layout = chart[:legend][:layout]
    assert_not_nil(layout)
    assert_in_delta(0.1, layout[:x], 0.001)
    assert_in_delta(0.8, layout[:y], 0.001)
    assert_in_delta(0.8, layout[:width], 0.001)
    assert_in_delta(0.15, layout[:height], 0.001)
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart protection" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     protection: { chart_object: true, data: true, formatting: false,
                                   selection: true, user_interface: true })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    prot = chart[:protection]
    assert_not_nil(prot)
    assert_equal(true, prot[:chart_object])
    assert_equal(true, prot[:data])
    assert_equal(false, prot[:formatting])
    assert_equal(true, prot[:selection])
    assert_equal(true, prot[:user_interface])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart printSettings with full options" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: {
                       header_footer: { odd_header: "&CTitle", odd_footer: "&CPage &P" },
                       page_margins: { bottom: 0.75, left: 0.7, right: 0.7, top: 0.75, header: 0.3, footer: 0.3 },
                       page_setup: { orientation: "landscape", paper_size: 9 }
                     })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ps = chart[:print_settings]
    assert_not_nil(ps)
    assert_equal("&CTitle", ps[:header_footer][:odd_header])
    assert_equal("&CPage &P", ps[:header_footer][:odd_footer])
    assert_in_delta(0.75, ps[:page_margins][:bottom])
    assert_in_delta(0.7, ps[:page_margins][:left])
    assert_in_delta(0.7, ps[:page_margins][:right])
    assert_in_delta(0.75, ps[:page_margins][:top])
    assert_in_delta(0.3, ps[:page_margins][:header])
    assert_in_delta(0.3, ps[:page_margins][:footer])
    assert_equal(:landscape, ps[:page_setup][:orientation])
    assert_equal(9, ps[:page_setup][:paper_size])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart printSettings with pageMargins only" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     print_settings: {
                       page_margins: { bottom: 1.0, left: 0.5, right: 0.5, top: 1.0, header: 0.5, footer: 0.5 }
                     })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    ps = chart[:print_settings]
    assert_not_nil(ps)
    assert_in_delta(1.0, ps[:page_margins][:bottom])
    assert_in_delta(0.5, ps[:page_margins][:left])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips dLbl layout with x and y offsets" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                data_labels: { show_value: true,
                                               labels: [{ index: 0, layout: { x: 0.05, y: -0.03 }, show_value: true }] } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    labels = chart[:data_labels][:labels]
    assert_equal(1, labels.size)
    lbl = labels.first
    assert_not_nil(lbl[:layout])
    assert_in_delta(0.05, lbl[:layout][:x])
    assert_in_delta(-0.03, lbl[:layout][:y])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart-level default font (chart_font)" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     chart_space: { font: { size: 12, bold: true, name: "Arial", color: "333333" } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    cf = chart[:chart_space][:font]
    assert_not_nil(cf)
    assert_in_delta(12.0, cf[:size])
    assert_equal(true, cf[:bold])
    assert_equal("Arial", cf[:name])
    assert_equal("333333", cf[:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title layout positioning" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1" }],
                     title: { text: "Positioned", layout: { x: 0.1, y: 0.02, width: 0.8, height: 0.05 } },
                     category_axis: { title: { text: "Cat", layout: { x: 0.3, y: 0.9 } } },
                     value_axis: { title: { text: "Val", layout: { x: 0.01, y: 0.4 } } })
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first

    tl = chart[:title][:layout]
    assert_not_nil(tl)
    assert_in_delta(0.1, tl[:x])
    assert_in_delta(0.02, tl[:y])
    assert_in_delta(0.8, tl[:width])
    assert_in_delta(0.05, tl[:height])

    ctl = chart[:category_axis][:title][:layout]
    assert_not_nil(ctl)
    assert_in_delta(0.3, ctl[:x])
    assert_in_delta(0.9, ctl[:y])

    vtl = chart[:value_axis][:title][:layout]
    assert_not_nil(vtl)
    assert_in_delta(0.01, vtl[:x])
    assert_in_delta(0.4, vtl[:y])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips trendline label layout and text" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                trendlines: { type: "linear",
                                              label: { text: "Custom Trend",
                                                       layout: { x: 0.45, y: 0.25 } } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    tl = chart[:series].first[:trendlines].first[:label]
    assert_not_nil(tl)
    assert_equal("Custom Trend", tl[:text])
    assert_not_nil(tl[:layout])
    assert_in_delta(0.45, tl[:layout][:x])
    assert_in_delta(0.25, tl[:layout][:y])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips error bar fill_color and no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { value_type: "fixedVal", value: 5, fill: { color: "FF0000" }, line: { color: "0000FF" } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    eb = chart[:series].first[:error_bars].first
    assert_not_nil(eb)
    assert_equal("FF0000", eb[:fill][:color][:rgb])
    assert_equal("0000FF", eb[:line][:color][:rgb])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips error bar no_fill" do
    xlsx_tempfile = Tempfile.new(["xlsxrb-test", ".xlsx"])
    xlsx_path = xlsx_tempfile.path
    xlsx_tempfile.close

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     series: [{ values: "Sheet1!$A$1",
                                error_bars: { value_type: "fixedVal", value: 5, fill: { none: true } } }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    eb = chart[:series].first[:error_bars].first
    assert_not_nil(eb)
    assert_equal(true, eb[:fill][:none])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips chart title rotation" do
    xlsx_path = File.join(Dir.tmpdir, "reader_title_rot_#{Process.pid}.xlsx")
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     title: { text: "Rotated", rotation: -90 },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(-90, chart[:title][:rotation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "round-trips axis title rotation" do
    xlsx_path = File.join(Dir.tmpdir, "reader_axtitle_rot_#{Process.pid}.xlsx")
    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_chart(type: :bar,
                     category_axis: { title: { text: "Category", rotation: -90 } },
                     value_axis: { title: { text: "Value", rotation: 0 } },
                     series: [{ values: "Sheet1!$A$1" }])
    writer.write(xlsx_path)

    reader = Xlsxrb::Ooxml::Reader.new(xlsx_path)
    chart = reader.charts.first
    assert_equal(-90, chart[:category_axis][:title][:rotation])
    assert_equal(0, chart[:value_axis][:title][:rotation])
  ensure
    File.delete(xlsx_path) if xlsx_path && File.exist?(xlsx_path)
  end

  test "reads workbook with lower case sharedstrings.xml" do
    raw_xlsx = Xlsxrb.write do |w|
      w.sheet("Sheet1") { |s| s.row(["CaseInsensitiveString"]) }
    end

    # Create modified ZIP where xl/sharedStrings.xml is named xl/sharedstrings.xml
    src_reader = Xlsxrb::Ooxml::ZipReader.open(raw_xlsx)
    modified_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        target_name = name == "xl/sharedStrings.xml" ? "xl/sharedstrings.xml" : name
        w.add_entry(target_name, content || "")
      end
    end
    src_reader.close

    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    sheet = wb.sheets.first
    assert_equal("CaseInsensitiveString", sheet.row_at(0)[0].value)
  end

  test "parses rows sequentially when row element has no r attribute" do
    sheet_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row>
            <c r="A1"><v>10</v></c>
          </row>
          <row>
            <c r="A2"><v>20</v></c>
          </row>
          <row r="5">
            <c r="A5"><v>50</v></c>
          </row>
          <row>
            <c r="A6"><v>60</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    # Direct string parsing
    rows = Xlsxrb::Ooxml::WorksheetParser.each_row(sheet_xml).to_a
    assert_equal(4, rows.size)
    assert_equal(0, rows[0].index)
    assert_equal(10, rows[0][0].value)
    assert_equal(1, rows[1].index)
    assert_equal(20, rows[1][0].value)
    assert_equal(4, rows[2].index)
    assert_equal(50, rows[2][0].value)
    assert_equal(5, rows[3].index)
    assert_equal(60, rows[3][0].value)

    # Streaming IO parsing
    stream_rows = Xlsxrb::Ooxml::WorksheetParser.each_row(StringIO.new(sheet_xml)).to_a
    assert_equal([0, 1, 4, 5], stream_rows.map(&:index))

    # Event stream parsing
    events = Xlsxrb::Ooxml::WorksheetParser.each_event(sheet_xml).to_a
    row_starts = events.select { |e| e.type == :row_start }
    assert_equal([0, 1, 4, 5], row_starts.map { |e| e.args[0] })
  end

  test "parses cells with whitespace and newlines between child elements" do
    sheet_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="s">
              <v>
                0
              </v>
            </c>
            <c r="B1">
              <f>
                1+1
              </f>
              <v>
                2
              </v>
            </c>
            <c r="C1" t="str">
              <v>Hello World</v>
            </c>
          </row>
        </sheetData>
      </worksheet>
    XML

    sst = ["SharedText"]
    rows = Xlsxrb::Ooxml::WorksheetParser.each_row(sheet_xml, shared_strings: sst).to_a
    assert_equal(1, rows.size)
    row = rows.first
    assert_equal("SharedText", row[0].value)
    assert_equal(2, row[1].value)
    assert_equal("1+1", row[1].formula_expression)
    assert_equal("Hello World", row[2].value)
  end

  test "normalizes CRLF and lone CR to LF per XML 1.0 Section 2.11" do
    sst_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
        <si><t>Line 1\r\nLine 2\rLine 3\nLine 4</t></si>
        <si><r><t>Run 1\r\n</t></r><r><t>Run 2\rRun 3</t></r></si>
      </sst>
    XML

    sst = Xlsxrb::Ooxml::SharedStringsParser.parse(sst_xml)
    assert_equal("Line 1\nLine 2\nLine 3\nLine 4", sst[0])
    assert_instance_of(Xlsxrb::Elements::RichText, sst[1])
    assert_equal("Run 1\nRun 2\nRun 3", sst[1].to_s)

    sheet_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="inlineStr"><is><t>Inline 1\r\nInline 2\rInline 3</t></is></c>
            <c r="B1" t="str"><v>Formula 1\r\nFormula 2\rFormula 3</v></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    rows = Xlsxrb::Ooxml::WorksheetParser.each_row(sheet_xml).to_a
    assert_equal("Inline 1\nInline 2\nInline 3", rows[0][0].value)
    assert_equal("Formula 1\nFormula 2\nFormula 3", rows[0][1].value)
  end

  test "reads workbook with UTF-16LE encoded worksheet XML" do
    raw_xlsx = Xlsxrb.write do |w|
      w.sheet("Sheet1") { |s| s.row(["UTF-16 Cell Value"]) }
    end

    src_reader = Xlsxrb::Ooxml::ZipReader.open(raw_xlsx)
    modified_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        if name == "xl/worksheets/sheet1.xml"
          utf16le = "\uFEFF#{content}".encode(Encoding::UTF_16LE).b
          w.add_binary_entry(name, utf16le)
        else
          w.add_binary_entry(name, (content || "").b)
        end
      end
    end
    src_reader.close

    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    sheet = wb.sheets.first
    assert_equal("UTF-16 Cell Value", sheet.row_at(0)[0].value)
  end

  test "reads workbook with custom namespace prefix on sheet and hyperlink relationships" do
    raw_xlsx = Xlsxrb.write do |w|
      w.sheet("Sheet1") { |s| s.row(["Hello"]) }
    end

    src_reader = Xlsxrb::Ooxml::ZipReader.open(raw_xlsx)
    modified_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        if name == "xl/workbook.xml"
          custom_content = content.gsub('r:id="rId1"', 'xmlns:d3p1="http://schemas.openxmlformats.org/officeDocument/2006/relationships" d3p1:id="rId1"')
          w.add_binary_entry(name, custom_content.b)
        else
          w.add_binary_entry(name, (content || "").b)
        end
      end
    end
    src_reader.close

    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    assert_equal(1, wb.sheets.size)
    assert_equal("Sheet1", wb.sheets.first.name)
    assert_equal("Hello", wb.sheets.first.row_at(0)[0].value)

    Tempfile.create(["test", ".xlsx"]) do |tmp|
      tmp.binmode
      tmp.write(modified_io.string)
      tmp.flush

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal(["Sheet1"], reader.sheet_names)
    end
  end

  test "reads workbook with non-self-closing sheet and xf elements" do
    raw_xlsx = Xlsxrb.write do |w|
      w.sheet("Sheet1") { |s| s.row(["Cell 1"]) }
    end

    src_reader = Xlsxrb::Ooxml::ZipReader.open(raw_xlsx)
    modified_io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        case name
        when "xl/workbook.xml"
          custom_content = content.gsub(%r{<sheet\b([^>]*?)/>}m, '<sheet \1></sheet>')
          w.add_binary_entry(name, custom_content.b)
        when "xl/styles.xml"
          custom_content = content.gsub(%r{<xf\b([^>]*?)/>}m, '<xf \1></xf>')
          w.add_binary_entry(name, custom_content.b)
        else
          w.add_binary_entry(name, (content || "").b)
        end
      end
    end
    src_reader.close

    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    assert_equal(1, wb.sheets.size)
    assert_equal("Sheet1", wb.sheets.first.name)
    assert_equal("Cell 1", wb.sheets.first.row_at(0)[0].value)

    Tempfile.create(["test", ".xlsx"]) do |tmp|
      tmp.binmode
      tmp.write(modified_io.string)
      tmp.flush

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal(["Sheet1"], reader.sheet_names)
      assert_predicate(reader.cell_xfs.size, :positive?)
    end
  end

  test "resolves renamed workbook part via root relationships" do
    sheet = Xlsxrb::Elements::Worksheet.new(
      name: "TestSheet",
      rows: [
        Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [
            Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Hello"),
            Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: "World")
          ]
        )
      ]
    )
    raw_xlsx = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [sheet]))

    # Rewrite package so xl/workbook.xml is at xl/custom_workbook.xml and _rels/.rels points to it
    modified_io = StringIO.new
    src_reader = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(raw_xlsx))
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        case name
        when "_rels/.rels"
          new_rels = content.sub('Target="xl/workbook.xml"', 'Target="xl/custom_workbook.xml"')
          w.add_binary_entry(name, new_rels.b)
        when "xl/workbook.xml"
          w.add_binary_entry("xl/custom_workbook.xml", content.b)
        when "xl/_rels/workbook.xml.rels"
          w.add_binary_entry("xl/_rels/custom_workbook.xml.rels", content.b)
        else
          w.add_binary_entry(name, (content || "").b)
        end
      end
    end
    src_reader.close

    # Test in-memory read
    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    assert_equal(1, wb.sheets.size)
    assert_equal("TestSheet", wb.sheet(0).name)
    assert_equal("Hello", wb.sheet(0)["A1"].value)

    # Test streaming read
    stream_rows = []
    Xlsxrb.read(StringIO.new(modified_io.string)) do |s|
      s.each_row { |r| stream_rows << r.map(&:value) }
    end
    assert_equal([%w[Hello World]], stream_rows)

    # Test Ooxml::Reader
    Tempfile.create(["custom_wb", ".xlsx"]) do |tmp|
      tmp.binmode
      tmp.write(modified_io.string)
      tmp.flush

      reader = Xlsxrb::Ooxml::Reader.new(tmp.path)
      assert_equal(["TestSheet"], reader.sheet_names)
      assert_equal("Hello", reader.cells(sheet: 0)["A1"])
    end
  end

  test "recovers worksheet data when workbook.xml.rels is missing" do
    sheet = Xlsxrb::Elements::Worksheet.new(
      name: "FallbackSheet",
      rows: [
        Xlsxrb::Elements::Row.new(
          index: 0,
          cells: [
            Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Data1"),
            Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 1, value: 42)
          ]
        )
      ]
    )
    raw_xlsx = Xlsxrb.write(Xlsxrb::Elements::Workbook.new(sheets: [sheet]))

    # Omit xl/_rels/workbook.xml.rels from the package
    modified_io = StringIO.new
    src_reader = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(raw_xlsx))
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        next if name == "xl/_rels/workbook.xml.rels"

        w.add_binary_entry(name, (content || "").b)
      end
    end
    src_reader.close

    wb = Xlsxrb.load(StringIO.new(modified_io.string))
    assert_equal(1, wb.sheets.size)
    assert_equal("FallbackSheet", wb.sheet(0).name)
    assert_equal("Data1", wb.sheet(0)["A1"].value)
    assert_equal(42, wb.sheet(0)["B1"].value)
  end

  test "SparklineGroupsListener parses sparkline groups and elements" do
    xml = <<~XML
      <x14:sparklineGroups xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                           xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
        <x14:sparklineGroup type="column" displayEmptyCellsAs="gap" markers="1" high="true" manualMax="100.5" manualMin="10.0" lineWeight="2.5">
          <x14:colorSeries rgb="FFFF0000"/>
          <x14:colorHigh rgb="FF00FF00"/>
          <x14:sparklines>
            <x14:sparkline>
              <xm:f>Sheet1!A1:A5</xm:f>
              <xm:sqref>B1</xm:sqref>
            </x14:sparkline>
          </x14:sparklines>
        </x14:sparklineGroup>
      </x14:sparklineGroups>
    XML
    listener = Xlsxrb::Ooxml::Reader::SparklineGroupsListener.new
    parser = REXML::Parsers::SAX2Parser.new(xml)
    parser.listen(listener)
    parser.parse

    assert_equal(1, listener.groups.size)
    g = listener.groups.first
    assert_equal("column", g[:type])
    assert_equal("gap", g[:display_empty_cells_as])
    assert_equal(true, g[:markers])
    assert_equal(true, g[:high])
    assert_nil(g[:low])
    assert_equal(100.5, g[:manual_max])
    assert_equal(10.0, g[:manual_min])
    assert_equal(2.5, g[:line_weight])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FFFF0000"), g[:color_series])
    assert_equal(Xlsxrb::Elements::Color.new(rgb: "FF00FF00"), g[:color_high])
    assert_equal(1, g[:sparklines].size)
    assert_equal("Sheet1!A1:A5", g[:sparklines].first[:formula])
    assert_equal("B1", g[:sparklines].first[:sqref])
  end

  test "VmlHeaderFooterListener parses VML drawing shapes and image relations" do
    vml = <<~XML
      <xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shape id="LH" o:spid="_x0000_s1025" type="#_x0000_t75">
          <v:imagedata o:relid="rId1" o:title="company_logo"/>
        </v:shape>
        <v:shape id="RF" o:spid="_x0000_s1026" type="#_x0000_t75">
          <v:imagedata o:relid="rId2" o:title="signature"/>
        </v:shape>
      </xml>
    XML
    listener = Xlsxrb::Ooxml::Reader::VmlHeaderFooterListener.new
    parser = REXML::Parsers::SAX2Parser.new(vml)
    parser.listen(listener)
    parser.parse

    assert_equal(2, listener.shapes.size)
    assert_equal("LH", listener.shapes[0][:id])
    assert_equal("rId1", listener.shapes[0][:rel_id])
    assert_equal("company_logo", listener.shapes[0][:title])
    assert_equal("RF", listener.shapes[1][:id])
    assert_equal("rId2", listener.shapes[1][:rel_id])
  end

  test "resolves header_footer_images via load and read from zip containing legacyDrawingHF" do
    wb = Xlsxrb.build do |b|
      b.sheet("Report") do |s|
        s.row(["Header Image Test"])
      end
    end
    raw_xlsx = Xlsxrb.write(wb)

    fake_png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15c4".b
    vml_content = <<~VML
      <xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shape id="LH" o:spid="_x0000_s1025" type="#_x0000_t75">
          <v:imagedata o:relid="rIdImage1" o:title="logo"/>
        </v:shape>
      </xml>
    VML
    vml_rels = <<~RELS
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdImage1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image_lh.png"/>
      </Relationships>
    RELS

    rels_content = <<~RELS
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdHF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
      </Relationships>
    RELS

    modified_io = StringIO.new
    src_reader = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(raw_xlsx))
    Xlsxrb::Ooxml::ZipWriter.open(modified_io) do |w|
      src_reader.each_entry do |name, content|
        if name == "xl/worksheets/sheet1.xml"
          injected = content.sub("</worksheet>", '<legacyDrawingHF r:id="rIdHF1"/></worksheet>')
          w.add_binary_entry(name, injected.b)
        else
          w.add_binary_entry(name, (content || "").b)
        end
      end
      w.add_binary_entry("xl/worksheets/_rels/sheet1.xml.rels", rels_content.b)
      w.add_binary_entry("xl/drawings/vmlDrawing1.vml", vml_content.b)
      w.add_binary_entry("xl/drawings/_rels/vmlDrawing1.vml.rels", vml_rels.b)
      w.add_binary_entry("xl/media/image_lh.png", fake_png)
    end
    src_reader.close

    loaded = Xlsxrb.load(StringIO.new(modified_io.string))
    ws = loaded.sheet(0)
    assert_equal(1, ws.header_footer_images.size)
    hf_img = ws.header_footer_images.first
    assert_instance_of(Xlsxrb::Elements::HeaderFooterImage, hf_img)
    assert_equal(:left_header, hf_img.position)
    assert_equal("image_lh.png", hf_img.filename)
    assert_equal("png", hf_img.extension)
    assert_equal("image/png", hf_img.content_type)
    assert_equal(fake_png, hf_img.data)

    Xlsxrb.read(StringIO.new(modified_io.string)) do |st_sheet|
      assert_equal(1, st_sheet.header_footer_images.size)
      st_img = st_sheet.header_footer_images.first
      assert_instance_of(Xlsxrb::Elements::HeaderFooterImage, st_img)
      assert_equal(:left_header, st_img.position)
      assert_equal("image_lh.png", st_img.filename)
      assert_equal("png", st_img.extension)
      assert_equal("image/png", st_img.content_type)
      assert_equal(fake_png, st_img.data)

      mat = st_sheet.load
      assert_equal(1, mat.header_footer_images.size)
      assert_equal(:left_header, mat.header_footer_images.first.position)
    end
  end

  test "Xlsxrb.load strips sheetData safely around non-tag text, namespaced tags, and unclosed tags" do
    bytes = Xlsxrb.write do |w|
      w.sheet("Edge") do |s|
        s.header_footer(odd_header: "prefix sheetData suffix")
        s.row(%w[sheetData ok])
        s.merge("A1:B1")
      end
    end
    wb = Xlsxrb.load(StringIO.new(bytes))
    sheet = wb.sheet("Edge")
    assert_equal("sheetData", sheet["A1"].value)
    assert_equal(["A1:B1"], sheet.merged_cells)
    assert_equal("prefix sheetData suffix", sheet.header_footer.odd_header)

    plain = %(<worksheet><sheetData><row r="1"/></sheetData><mergeCells/></worksheet>)
    assert_equal(%(<worksheet><sheetData/><mergeCells/></worksheet>), Xlsxrb.send(:strip_sheet_data, plain))

    ns_xml = %(<x:worksheet><x:headerFooter><x:oddHeader>sheetData</x:oddHeader></x:headerFooter><x:sheetData r="1"><x:row/></x:sheetData><x:mergeCells/></x:worksheet>)
    assert_equal(
      %(<x:worksheet><x:headerFooter><x:oddHeader>sheetData</x:oddHeader></x:headerFooter><x:sheetData/><x:mergeCells/></x:worksheet>),
      Xlsxrb.send(:strip_sheet_data, ns_xml)
    )

    self_closing = %(<worksheet><sheetData/><mergeCells/></worksheet>)
    assert_equal(self_closing, Xlsxrb.send(:strip_sheet_data, self_closing))

    unclosed = %(<worksheet><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells><sheetData><row r="1"/></worksheet>)
    assert_equal(unclosed, Xlsxrb.send(:strip_sheet_data, unclosed))

    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |z|
      z.add_entry("[Content_Types].xml", %(<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>))
      z.add_entry("_rels/.rels", %(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>))
      z.add_entry("xl/workbook.xml", %(<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Broken" sheetId="1" r:id="rId1"/></sheets></workbook>))
      z.add_entry("xl/_rels/workbook.xml.rels", %(<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>))
      z.add_entry("xl/worksheets/sheet1.xml", %(<?xml version="1.0" encoding="UTF-8"?>#{unclosed}))
    end
    assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(io.string)) }
  end

  test "Xlsxrb.load reads workbook rels, sheet rels, drawing parts, and person.xml once per load" do
    png = "\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\b\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\nIDATx\x9cc`\x00\x00\x00\x02\x00\x01H\xaf\xa4q\x00\x00\x00\x00IEND\xaeB`\x82".b
    bytes = Xlsxrb.write do |w|
      w.sheet("First") do |s|
        s.row(%w[Label Val])
        s.row(["A", 10])
        s.row(["B", 20])
        s.hyperlink("A1", "https://example.com")
        s.comment("A1", "legacy note")
        s.threaded_comment("B1", "thread 1", author: "Alice")
        s.image(png, extension: "png", from_row: 0, from_column: 2)
        s.chart(type: :line, series: [{ categories: "First!$A$2:$A$3", values: "First!$B$2:$B$3" }])
      end
      w.sheet("Second") do |s|
        s.row(["S2"])
        s.threaded_comment("A1", "thread 2", author: "Alice")
      end
    end

    read_counts = Hash.new(0)
    owner_thread = Thread.current
    trace = TracePoint.new(:call) do |tp|
      # Guard inside the callback because TracePoint#enable ignores target_thread when target is given on Ruby 4.0.
      next unless Thread.current.equal?(owner_thread)

      read_counts[tp.binding.local_variable_get(:name)] += 1
    end
    wb = trace.enable(
      target: Xlsxrb::Ooxml::ZipReader.instance_method(:read_entry),
      target_thread: owner_thread
    ) do
      Xlsxrb.load(StringIO.new(bytes))
    end

    assert_equal(1, read_counts["xl/_rels/workbook.xml.rels"])
    assert_equal(1, read_counts["xl/worksheets/_rels/sheet1.xml.rels"])
    assert_equal(1, read_counts["xl/drawings/drawing1.xml"])
    assert_equal(1, read_counts["xl/drawings/_rels/drawing1.xml.rels"])
    assert_equal(1, read_counts["xl/persons/person.xml"])

    s1 = wb.sheet("First")
    s2 = wb.sheet("Second")
    assert_equal("https://example.com", s1.hyperlinks[0].url)
    assert_equal(["legacy note"], s1.comments.map(&:text))
    assert_equal(["thread 1"], s1.threaded_comments.map(&:text))
    assert_equal(["Alice"], s1.threaded_comments.map(&:author))
    assert_equal(["thread 2"], s2.threaded_comments.map(&:text))
    assert_equal(1, s1.images.size)
    assert_equal(1, s1.charts.size)
  end

  test "unwraps CDATA sections in inline string cells across WorksheetParser and WorksheetListener" do
    sheet_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData>
          <row r="1">
            <c r="A1" t="inlineStr"><is><t><![CDATA[C & <D>]]></t></is></c>
            <c r="B1" t="inlineStr"><is><t>prefix &amp; <![CDATA[mid <tag>]]> suffix</t></is></c>
          </row>
        </sheetData>
      </worksheet>
    XML

    parsed_rows = Xlsxrb::Ooxml::WorksheetParser.parse(sheet_xml)
    assert_equal(["C & <D>", "prefix & mid <tag> suffix"], parsed_rows.first.values)

    event_values = []
    Xlsxrb::Ooxml::WorksheetParser.each_event(sheet_xml) do |ev|
      event_values << ev.args[3] if ev.type == :cell
    end
    assert_equal(["C & <D>", "prefix & mid <tag> suffix"], event_values)

    listener = Xlsxrb::Ooxml::Reader::WorksheetListener.new([])
    Xlsxrb::Ooxml::XmlParser.parse(sheet_xml, listener)
    assert_equal("C & <D>", listener.cells["A1"])
    assert_equal("prefix & mid <tag> suffix", listener.cells["B1"])

    io = StringIO.new(+"".b)
    Xlsxrb::Ooxml::ZipWriter.open(io) do |z|
      z.add_entry("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
      z.add_entry("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
      z.add_entry("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
      z.add_entry("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
      z.add_entry("xl/worksheets/sheet1.xml", sheet_xml)
    end

    loaded = Xlsxrb.load(StringIO.new(io.string))
    assert_equal(["C & <D>", "prefix & mid <tag> suffix"], loaded.sheet(0).rows.first.values)
    Xlsxrb.read(StringIO.new(io.string)) do |sheet|
      assert_equal(["C & <D>", "prefix & mid <tag> suffix"], sheet.each_row.first.values)
    end
  end

  test "parses self-closing <is/> inline string cells as empty string across all paths" do
    sheet_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <x:worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <x:sheetData>
          <x:row r="1">
            <x:c r="A1" t="inlineStr"><x:is/></x:c>
            <x:c r="B1" t="inlineStr"><x:is /></x:c>
            <x:c r="C1" t="inlineStr"/>
          </x:row>
        </x:sheetData>
      </x:worksheet>
    XML

    row = Xlsxrb::Ooxml::WorksheetParser.parse(sheet_xml).first
    assert_equal(["", "", nil], row.cells.map(&:value))
    assert_equal(["", "", nil], row.values)

    event_values = []
    Xlsxrb::Ooxml::WorksheetParser.each_event(sheet_xml) do |ev|
      event_values << ev.args[3] if ev.type == :cell
    end
    assert_equal(["", "", nil], event_values)

    listener = Xlsxrb::Ooxml::Reader::WorksheetListener.new([])
    Xlsxrb::Ooxml::XmlParser.parse(sheet_xml, listener)
    assert_equal({ "A1" => "", "B1" => "" }, listener.cells)
  end

  test "writes and round-trips worksheet header/footer images alongside comments and background image via load and stream_read" do
    png_lh = "\x89PNG\r\n\x1a\nHEADER_LH".b
    png_rf = "\x89PNG\r\n\x1a\nFOOTER_RF".b
    bg_png = "\x89PNG\r\n\x1a\nBACKGROUND".b

    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [
        Xlsxrb::Elements::Worksheet.new(
          name: "HFImages",
          rows: [
            Xlsxrb::Elements::Row.new(
              index: 0,
              cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: "Report")]
            )
          ],
          comments: [Xlsxrb::Elements::Comment.new(ref: "A1", text: "VML comment")],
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

    loaded = Xlsxrb.load(StringIO.new(bytes))
    loaded_sheet = loaded.sheet(0)
    assert_equal(2, loaded_sheet.header_footer_images.size)
    lh, rf = loaded_sheet.header_footer_images
    assert_equal(:left_header, lh.position)
    assert_equal("png", lh.extension)
    assert_equal("image/png", lh.content_type)
    assert_equal(png_lh, lh.data)
    assert_equal(:right_footer, rf.position)
    assert_equal("png", rf.extension)
    assert_equal("image/png", rf.content_type)
    assert_equal(png_rf, rf.data)
    assert_equal(1, loaded_sheet.comments.size)
    assert_equal(bg_png, loaded_sheet.background_image.data)

    rewritten_bytes = Xlsxrb.write(loaded)
    reloaded = Xlsxrb.load(StringIO.new(rewritten_bytes))
    assert_equal([png_lh, png_rf], reloaded.sheet(0).header_footer_images.map(&:data))

    stream_hf_images = nil
    Xlsxrb.read(StringIO.new(bytes)) do |stream_sheet|
      stream_hf_images = stream_sheet.header_footer_images
    end
    assert_equal(2, stream_hf_images.size)
    assert_equal(%i[left_header right_footer], stream_hf_images.map(&:position))
    assert_equal([png_lh, png_rf], stream_hf_images.map(&:data))
  end
end
