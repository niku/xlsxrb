# frozen_string_literal: true

require "test_helper"
require "tempfile"
require "timeout"

class DosProtectionTest < Test::Unit::TestCase
  test "protects against XML Billion Laughs attack (entity expansion limit)" do
    billion_laughs_xml = <<~XML
      <?xml version="1.0" encoding="UTF-8"?>
      <!DOCTYPE lolz [
       <!ENTITY lol "lol">
       <!ELEMENT lolz (#PCDATA)>
       <!ENTITY lol1 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;">
       <!ENTITY lol2 "&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;&lol1;">
       <!ENTITY lol3 "&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;&lol2;">
       <!ENTITY lol4 "&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;&lol3;">
       <!ENTITY lol5 "&lol4;&lol4;&lol4;&lol4;&lol4;&lol4;&lol4;&lol4;&lol4;&lol4;">
       <!ENTITY lol6 "&lol5;&lol5;&lol5;&lol5;&lol5;&lol5;&lol5;&lol5;&lol5;&lol5;">
       <!ENTITY lol7 "&lol6;&lol6;&lol6;&lol6;&lol6;&lol6;&lol6;&lol6;&lol6;&lol6;">
       <!ENTITY lol8 "&lol7;&lol7;&lol7;&lol7;&lol7;&lol7;&lol7;&lol7;&lol7;&lol7;">
       <!ENTITY lol9 "&lol8;&lol8;&lol8;&lol8;&lol8;&lol8;&lol8;&lol8;&lol8;&lol8;">
      ]>
      <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <si><t>&lol9;</t></si>
      </sst>
    XML

    zip_tempfile = Tempfile.new(["xlsxrb-dos", ".xlsx"])
    zip_path = zip_tempfile.path
    zip_tempfile.close

    begin
      generator = Xlsxrb::Ooxml::ZipGenerator.new(zip_path)
      generator.add_entry("xl/sharedStrings.xml", billion_laughs_xml)
      generator.add_entry("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
      generator.add_entry("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
      generator.add_entry("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
      generator.add_entry("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')
      generator.generate

      error = assert_raises(Xlsxrb::ParseError) do
        Xlsxrb.load(zip_path)
      end

      # REXML limits entity expansions; its RuntimeError is reported as ParseError.
      assert_match(/entity expansions exceeded/i, error.message)
    ensure
      FileUtils.rm_f(zip_path)
    end
  end

  # Note on Zip Bomb protection:
  # The `rubyzip` gem does not strictly prevent decompression of highly compressed archives (Zip Bombs)
  # on its own unless explicitly checked (e.g. tracking bytes read vs compressed size).
  # However, Xlsxrb provides a streaming read API (`Xlsxrb.read`) that avoids loading
  # the entire payload into memory at once. Users parsing untrusted files with `Xlsxrb.read`
  # should be aware of memory limitations.

  SML_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  test "the word hyperlink outside a tag does not stop the hyperlink scan from advancing" do
    [
      "<hyperlinks>hyperlink</hyperlinks>",
      %(<hyperlinks ref="A1">hyperlink</hyperlinks>),
      "<!-- hyperlinks> hyperlink -->"
    ].each do |markup|
      within(5, markup) { Xlsxrb.load(StringIO.new(workbook_bytes(sheet: sheet_xml(%(<row r="1"><c r="A1"><v>1</v></c></row>), after: markup)))) }
    end

    links = %(<hyperlinks><hyperlink ref="A1" location="S!A1" display="hyperlink"/>hyperlink<hyperlink ref="B2" location="S!B2"/></hyperlinks>)
    assert_equal(
      [{ ref: "A1", display: "hyperlink", location: "S!A1" }, { ref: "B2", location: "S!B2" }],
      Xlsxrb::Ooxml::WorksheetParser.parse_hyperlinks(sheet_xml("", after: links))
    )
  end

  test "deeply nested elements raise ParseError instead of taking time proportional to the depth squared" do
    depth = 40_000
    workbook = %(<workbook #{SML_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>#{"<a>" * depth}#{"</a>" * depth}</workbook>)
    bytes = workbook_bytes("xl/workbook.xml" => workbook)

    within(5, "load") { assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(bytes)) } }
    error = within(5, "read") { assert_raise(Xlsxrb::ParseError) { Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row(&:values) } } }
    assert_match(/nested more than 256 levels/, error.message)

    nested = %(<workbook #{SML_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>#{"<a>" * 200}#{"</a>" * 200}</workbook>)
    assert_equal ["S"], Xlsxrb.load(StringIO.new(workbook_bytes("xl/workbook.xml" => nested))).sheets.map(&:name)
  end

  test "malformed XML in a part raises ParseError" do
    error = assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(workbook_bytes("xl/workbook.xml" => "<workbook><sheets>"))) }
    assert_match(/\AMalformed XML: /, error.message)
    assert_not_include error.message, "\n"
  end

  test "the default limits are 1 GiB of decompressed bytes for an archive and 10,000,000 cells for Xlsxrb.load" do
    assert_equal(10_000_000, Xlsxrb::DEFAULT_MAX_CELLS)
    assert_equal(1024 * 1024 * 1024, Xlsxrb::Ooxml::ZipReader::DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE)

    bytes = Xlsxrb.write { |w| w.sheet("S1") { |s| s.row([1]) } }
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| assert_equal(1024 * 1024 * 1024, zip.max_total_uncompressed_size) }
    Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), max_total_uncompressed_size: nil) { |zip| assert_nil(zip.max_total_uncompressed_size) }
    assert_equal(1024 * 1024 * 1024, Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes)).max_total_uncompressed_size)
    assert_nil(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(bytes), max_total_uncompressed_size: nil).max_total_uncompressed_size)
  end

  test "Xlsxrb.load and Xlsxrb.read apply the default limits, and nil turns a limit off" do
    # The defaults are too large to reach in a test, so a child process lowers the constants they come from.
    script = <<~'RUBY'
      require "xlsxrb"
      require "stringio"

      bytes = Xlsxrb.write do |w|
        w.sheet("S1") { |s| s.row(["X" * 800, 2, 3]) }
        w.sheet("S2") { |s| s.row(["Y" * 800, 5, 6, 7]) }
      end
      outcome = lambda do |&call|
        call.call
        "ok"
      rescue Xlsxrb::ResourceLimitError => e
        "#{e.class}: #{e.message}"
      end
      lower = lambda do |owner, name, value|
        owner.send(:remove_const, name)
        owner.const_set(name, value)
      end
      iterate = ->(sheet) { sheet.each_row(&:values) }

      lower.call(Xlsxrb, :DEFAULT_MAX_CELLS, 6)
      puts outcome.call { Xlsxrb.load(StringIO.new(bytes)) }
      puts outcome.call { Xlsxrb.load(StringIO.new(bytes), max_cells: nil) }
      puts outcome.call { Xlsxrb.load(StringIO.new(bytes), max_cells: 7) }
      puts outcome.call { Xlsxrb.read(StringIO.new(bytes), &iterate) }
      puts outcome.call { Xlsxrb.read(StringIO.new(bytes), max_cells: 6, &iterate) }

      lower.call(Xlsxrb, :DEFAULT_MAX_CELLS, 10_000_000)
      lower.call(Xlsxrb::Ooxml::ZipReader, :DEFAULT_MAX_TOTAL_UNCOMPRESSED_SIZE, 1200)
      puts outcome.call { Xlsxrb.load(StringIO.new(bytes)) }
      puts outcome.call { Xlsxrb.load(StringIO.new(bytes), max_total_uncompressed_size: nil) }
      puts outcome.call { Xlsxrb.read(StringIO.new(bytes), &iterate) }
      puts outcome.call { Xlsxrb.read(StringIO.new(bytes), max_total_uncompressed_size: nil, &iterate) }
      puts outcome.call { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all) }
      puts outcome.call { Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), max_total_uncompressed_size: nil, &:read_all) }
    RUBY
    stdout, stderr, status = Open3.capture3(RbConfig.ruby, "-I", File.expand_path("../lib", __dir__), "-e", script)

    assert_true(status.success?, stderr)
    cells = "Xlsxrb::ResourceLimitError: Resource limit exceeded: cell count exceeds max_cells (6)"
    bytes = "Xlsxrb::ZipBombError: ZIP bomb detected: Total uncompressed size exceeds 1200 bytes"
    assert_equal([cells, "ok", "ok", "ok", cells, bytes, "ok", bytes, "ok", bytes, "ok"], stdout.lines(chomp: true))
  end

  test "Xlsxrb.load and Xlsxrb.read enforce the max_cells limit across sheets" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S1") do |s|
        s.row([1, 2, 3])
        s.row([4, 5])
      end
      w.sheet("S2") do |s|
        s.row([6, 7])
      end
    end

    # Exactly 7 cells succeeds.
    wb_ok = Xlsxrb.load(StringIO.new(bytes), max_cells: 7)
    assert_equal(2, wb_ok.sheets.size)

    # 6 cells fails in Xlsxrb.load.
    err_load = assert_raise(Xlsxrb::ResourceLimitError) { Xlsxrb.load(StringIO.new(bytes), max_cells: 6) }
    assert_match(/max_cells \(6\)/, err_load.message)

    # 6 cells fails across Xlsxrb.read streaming modes (each_row, each_row_values, each_cell, sheet.load).
    err_stream = assert_raise(Xlsxrb::ResourceLimitError) do
      Xlsxrb.read(StringIO.new(bytes), max_cells: 6) { |s| s.each_row(&:values) }
    end
    assert_match(/max_cells \(6\)/, err_stream.message)

    assert_raise(Xlsxrb::ResourceLimitError) do
      Xlsxrb.read(StringIO.new(bytes), max_cells: 6) { |s| s.each_row_values { |_v| nil } }
    end
    assert_raise(Xlsxrb::ResourceLimitError) do
      Xlsxrb.read(StringIO.new(bytes), max_cells: 6) { |s| s.each_cell { |_c| nil } }
    end
    assert_raise(Xlsxrb::ResourceLimitError) do
      Xlsxrb.read(StringIO.new(bytes), max_cells: 6, &:load)
    end

    assert_raise(ArgumentError) { Xlsxrb.load(StringIO.new(bytes), max_cells: 0) }
    assert_raise(ArgumentError) { Xlsxrb.read(StringIO.new(bytes), max_cells: -1) { |_s| nil } }
  end

  test "the names of the fields of a pivot table take time in proportion to equal header cells" do
    omit "RBS runtime checks take most of the time" if defined?(RBS::Test)

    header = ["a"] * 16_384
    started = Process.clock_gettime(Process::CLOCK_MONOTONIC)
    names = Xlsxrb::DslHelpers.pivot_header_names("A1:XFD2") { header }
    assert_operator(Process.clock_gettime(Process::CLOCK_MONOTONIC) - started, :<, 2) # It took 60 s.
    assert_equal(["a", *(2..16_384).map { |number| "a#{number}" }], names)
  end

  test "the errors of a loaded workbook take time in proportion to its protected ranges and rules" do
    omit "RBS runtime checks take most of the time" if defined?(RBS::Test)

    ranges = Array.new(20_000) { |i| Xlsxrb::Elements::ProtectedRange.new(name: "r#{i}", sqref: "A1") }
    sqref = (1..2000).map { |row| "A#{row * 2}" }.join(" ")
    rules = Array.new(2000) { |i| Xlsxrb::Elements::ConditionalFormat.new(sqref: sqref, type: :expression, formulas: ["A1"], priority: i + 1) }
    book = Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }
    sheet = book.sheet("S").with(protected_ranges: ranges, conditional_formats: rules)
    started = Process.clock_gettime(Process::CLOCK_MONOTONIC)
    assert_equal([], book.with(sheets: [sheet]).errors)
    assert_operator(Process.clock_gettime(Process::CLOCK_MONOTONIC) - started, :<, 5) # It took 26 s.

    twice = [*ranges.first(3), ranges[1].with(name: "R1")]
    broken = rules.first(2).map { |rule| rule.with(sqref: "nowhere") }
    errors = book.with(sheets: [sheet.with(protected_ranges: twice, conditional_formats: broken)]).errors.map(&:message)
    assert_equal(1, errors.count { |message| message.include?('"R1" has the name of another one') })
    assert_equal(2, errors.count { |message| message.include?("nowhere") })
  end

  test "Xlsxrb.load counts rows without cells and the text of shared formulas toward its limits" do
    rewrite = lambda do |sheet_data|
      parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(Xlsxrb.write { |w| w.sheet("S") { |s| s.row([1]) } }), &:read_all)
      io = StringIO.new("".b)
      writer = Xlsxrb::Ooxml::ZipWriter.new(io)
      parts.each { |name, content| writer.add_entry(name, name == "xl/worksheets/sheet1.xml" ? content.sub(%r{<sheetData>.*</sheetData>}m, "<sheetData>#{sheet_data}</sheetData>") : content) }
      writer.close
      io.string
    end
    rows = rewrite.call("<row/>" * 9)
    assert_equal(9, Xlsxrb.load(StringIO.new(rows), max_cells: 9).sheet(0).rows.size)
    assert_raise_message("Resource limit exceeded: cell count exceeds max_cells (8)") { Xlsxrb.load(StringIO.new(rows), max_cells: 8) }

    text = "A1#{"+1" * 4000}"
    members = (2..101).map { |row| %(<row r="#{row}"><c r="B#{row}"><f t="shared" si="0"/><v>1</v></c></row>) }.join
    shared = rewrite.call(%(<row r="1"><c r="B1"><f t="shared" ref="B1:B101" si="0">#{text}</f><v>1</v></c></row>#{members}))
    assert_operator shared.bytesize, :<, 10_000
    limit = 100 * text.bytesize
    [nil, 1000].each do |max_cells|
      assert_equal(101, Xlsxrb.load(StringIO.new(shared), max_cells: max_cells, max_total_uncompressed_size: limit + 100_000).sheet(0).rows.size)
      assert_equal(101, Xlsxrb.load(StringIO.new(shared), max_cells: max_cells, max_total_uncompressed_size: nil).sheet(0).rows.size)
      assert_raise_message("ZIP bomb detected: Total uncompressed size exceeds #{limit} bytes") do
        Xlsxrb.load(StringIO.new(shared), max_cells: max_cells, max_total_uncompressed_size: limit)
      end
    end
  end

  # The byte scanner stops at these cells, and can search to the end of the row for a part that is not there.
  test "a row of cells that are written in an unusual way takes a time in proportion to their number" do
    omit "Measures a time, which RBS runtime checks change" if defined?(RBS::Test)

    parser = Xlsxrb::Ooxml::WorksheetParser
    ['<c s="1" r="A1"><v>1</v></c>', '<c r="A1"><f>B1</f></c>', "<c/>"].each do |cell|
      small, large = [2_000, 16_000].map do |count|
        row = (cell * count).b
        Array.new(3) do
          start = Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID)
          parser.send(:fast_scan_row_values, row, 0, row.bytesize, [])
          parser.send(:fast_scan_cells_direct, row, 0, row.bytesize, [], 0) { |_cell| nil }
          Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID) - start
        end.min
      end
      assert_operator(large / small, :<, 25.0, "#{cell}: 2,000 cells took #{small.round(4)} s and 16,000 cells #{large.round(4)} s")
    end
  end

  # A file with a formula like this one in its first rows and nothing more is small when it is compressed.
  test "the rows after the last shared formula take a time in proportion to their number" do
    scan = lambda do |count|
      plain = Array.new(count) { |i| %(<row r="#{i + 3}"><c r="A#{i + 3}"><v>#{i}</v></c><c r="B#{i + 3}"><v>1</v></c></row>) }.join
      xml = %(<worksheet><sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1+1</f></c></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row>#{plain}</sheetData></worksheet>)
      Array.new(3) do
        rows = 0
        start = Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID)
        Xlsxrb::Ooxml::WorksheetParser.send(:fast_scan_rows_direct, xml, [], "sheet1.xml") { rows += 1 }
        assert_equal(count + 2, rows)
        Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID) - start
      end.min
    end
    omit "Measures a time, which RBS runtime checks change" if defined?(RBS::Test)

    scan.call(100)
    small = scan.call(4_000)
    large = scan.call(32_000)
    # The time was 60 times as long when each row was searched from to the end of the sheet.
    assert_operator(large / small, :<, 25.0, "4,000 rows took #{small.round(4)} s and 32,000 rows #{large.round(4)} s")
  end

  test "max_cells counts raw XML cells rather than synthetic pad_empty_cells placeholders" do
    bytes = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([nil, nil, "X"]) # 1 raw cell at C1
        s.row([nil, "Y"])      # 1 raw cell at B2
      end
    end

    wb = Xlsxrb.load(StringIO.new(bytes), max_cells: 2)
    assert_equal([[nil, nil, "X"], [nil, "Y"]], wb.sheet(0).each_row_values(pad_empty_cells: true).to_a)
    assert_equal([3, 2], wb.sheet(0).each_row(pad_empty_cells: true).map { |r| r.cells.size })

    stream_rows = nil
    stream_values = nil
    stream_cells = nil
    Xlsxrb.read(StringIO.new(bytes), max_cells: 2) do |ss|
      stream_rows = ss.each_row(pad_empty_cells: true).map { |r| r.cells.size }
    end
    Xlsxrb.read(StringIO.new(bytes), max_cells: 2) do |ss|
      stream_values = ss.each_row_values(pad_empty_cells: true).to_a
    end
    Xlsxrb.read(StringIO.new(bytes), max_cells: 2) do |ss|
      stream_cells = ss.each_cell(pad_empty_cells: true).map { |c| [c.row_index, c.column_index, c.value] }
    end
    assert_equal([3, 2], stream_rows)
    assert_equal([[nil, nil, "X"], [nil, "Y"]], stream_values)
    assert_equal([[0, 0, nil], [0, 1, nil], [0, 2, "X"], [1, 0, nil], [1, 1, "Y"]], stream_cells)

    assert_raise(Xlsxrb::ResourceLimitError) { Xlsxrb.load(StringIO.new(bytes), max_cells: 1) }
    assert_raise(Xlsxrb::ResourceLimitError) do
      Xlsxrb.read(StringIO.new(bytes), max_cells: 1) { |ss| ss.each_row(pad_empty_cells: true, &:values) }
    end
  end

  test "a row number above Excel's last row raises ParseError" do
    ["1048577", "4000000000", "9" * 200_000].each do |number|
      bytes = workbook_bytes(sheet: sheet_xml(%(<row r="#{number}"><c r="A1"><v>1</v></c></row>)))

      within(5, "load #{number.size}") { assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(bytes)) } }
      within(5, "read #{number.size}") do
        assert_raise(Xlsxrb::ParseError) { Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row(pad_empty_rows: true, &:values) } }
      end
    end

    last_row = workbook_bytes(sheet: sheet_xml(%(<row r="1048576"><c r="A1048576"><v>1</v></c></row>)))
    assert_equal [1_048_575], Xlsxrb.load(StringIO.new(last_row)).sheets.first.rows.map(&:index)
  end

  test "cell values of more digits than a number has are not converted, and shared string indexes out of range are empty" do
    digits = "7" * 2_000_000
    cells = [
      %(<c r="A1"><v>1234567890123456789</v></c>),
      %(<c r="B1"><v>12345678901234567890123</v></c>),
      %(<c r="C1" t="n"><v>-12345678901234567890123</v></c>),
      %(<c r="D1"><v>#{digits}</v></c>),
      %(<c r="E1" t="s"><v>99999999999999999999999</v></c>),
      %(<c r="F1" t="s"><v>-1</v></c>),
      %(<c r="G1" t="s"><v>0</v></c>)
    ].join
    bytes = workbook_bytes(sheet: sheet_xml(%(<row r="1">#{cells}</row>)))

    values = within(5, "read") { first_stream_sheet(bytes) { |sheet| sheet.each_row.first.values } }
    # Integers keep every digit, as before; only text too long to be a number is left as text.
    assert_equal [1_234_567_890_123_456_789, 12_345_678_901_234_567_890_123, -12_345_678_901_234_567_890_123, digits, "", "", "a"], values
    assert_equal values, within(5, "load") { Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.first.cells.map(&:value) }

    typed = workbook_bytes(sheet: sheet_xml(%(<row r="1"><c r="A1" t="n"><v>#{digits}</v></c></row>)))
    assert_raise(Xlsxrb::ParseError) { Xlsxrb.load(StringIO.new(typed)).sheets.first.rows.first.cells.map(&:value) }
  end

  test "rows with unclosed cell or inline string tags raise ParseError instead of rescanning the row for each tag" do
    count = 40_000
    {
      "c" => %(<c r="A1">) * count,
      "c with f" => %(<c r="A1"><f>) * count,
      "c after a closed cell" => %(<c r="A1"><v>1</v></c>#{%(<c r="B1">) * count}),
      "is" => %(<c r="A1" t="inlineStr"><is></c>) * count
    }.each do |label, cells|
      bytes = workbook_bytes(sheet: sheet_xml(%(<row r="1">#{cells}</row>)))

      within(5, "#{label} read") { assert_raise(Xlsxrb::ParseError, label) { Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row(&:values) } } }
      within(5, "#{label} load") { assert_raise(Xlsxrb::ParseError, label) { Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.each(&:cells) } }
    end

    cells = %(<c r="A1" t="inlineStr"><is><t>hi</t></is></c><c r="B1" s="0"/><x:c r="C1"><x:v>2</x:v></x:c> <c r="D1"/> )
    bytes = workbook_bytes(sheet: sheet_xml(%(<row r="1">#{cells}</row><row r="2"><c r="A2"/><c r="B2"/></row>)))
    assert_equal([["hi", nil, 2, nil], [nil, nil]], first_stream_sheet(bytes) { |sheet| sheet.each_row.map(&:values) })
    assert_equal([["hi", nil, 2, nil], [nil, nil]], Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.map { |row| row.cells.map(&:value) })
  end

  test "shared strings without text are read in time proportional to the part" do
    omit "Time limits do not hold under RBS runtime checks, which wrap every method call" if defined?(RBS::Test)

    count = 200_000
    empty = %(<sst #{SML_NS}>#{"<si></si>" * count}<si><t>last</t></si></sst>)
    runs = %(<sst #{SML_NS}><si>#{"<r><t>a</t></r>" * count}</si><si><t>x</t><rPh sb="0" eb="1"><t>y</t></rPh></si></sst>)

    strings = within(5, "empty") { Xlsxrb::Ooxml::SharedStringsParser.parse(empty) }
    assert_equal count + 1, strings.size
    assert_equal ["", "last"], strings.last(2).map(&:to_s)

    strings = within(5, "runs") { Xlsxrb::Ooxml::SharedStringsParser.parse(runs) }
    assert_equal ["a" * count, "x"], strings.map(&:to_s)
  end

  test "streamed rows are found in time proportional to the sheet when markup spans many chunks" do
    omit "Time limits do not hold under RBS runtime checks, which wrap every method call" if defined?(RBS::Test)

    megabyte = 1024 * 1024
    {
      "elements named like rows" => "<rowX" * (8 * megabyte / 5),
      "a row without an end tag" => %(<row r="1">#{"A" * (16 * megabyte)}),
      "a comment before the rows" => "<!--#{"x" * (16 * megabyte)}-->"
    }.each do |label, markup|
      bytes = workbook_bytes(sheet: sheet_xml(%(#{markup}<row r="5"><c r="A5"><v>1</v></c></row>)))
      read = -> { first_stream_sheet(bytes) { |sheet| sheet.each_row.map(&:values) } }
      if label == "a row without an end tag"
        within(15, label) { assert_raise(Xlsxrb::ParseError) { read.call } }
      else
        assert_equal([[1]], within(15, label) { read.call }, label)
      end
    end
  end

  test "a streamed row larger than the buffer limit raises ParseError" do
    bytes = workbook_bytes(sheet: sheet_xml(%(<row r="1">#{"A" * (51 * 1024 * 1024)})))

    error = assert_raise(Xlsxrb::ParseError) { Xlsxrb.read(StringIO.new(bytes)) { |sheet| sheet.each_row(&:values) } }
    assert_match(/exceeds 52428800 bytes/, error.message)
  end

  test "dimension stops searching a sheet that has neither a dimension nor sheet data" do
    omit "Time limits do not hold under RBS runtime checks, which wrap every method call" if defined?(RBS::Test)

    filler = %(<worksheet #{SML_NS}>#{"<a/>" * (16 * 1024 * 1024 / 4)}</worksheet>)
    filler_bytes = workbook_bytes(sheet: filler)
    assert_nil(within(10, "dimension") { first_stream_sheet(filler_bytes, &:dimension) })

    with_dimension = sheet_xml(%(<row r="1"><c r="A1"><v>1</v></c></row>), before: %(<dimension ref="A1:C3"/>))
    assert_equal "A1:C3", first_stream_sheet(workbook_bytes(sheet: with_dimension), &:dimension)
  end

  test "a percent sign in a date format code is literal text, not a strftime directive" do
    code = "yyyy#{"%999999d" * 100}"
    formatted = within(5, "format") { Xlsxrb::NumberFormatter.formatted(45_000.5, code) }
    assert_operator formatted.bytesize, :<, 2000

    assert_equal "2023%15", Xlsxrb::NumberFormatter.formatted(45_000.5, "yyyy%d")
    assert_equal "2023-03-15 %", Xlsxrb::NumberFormatter.formatted(45_000, "yyyy-mm-dd %")
    assert_equal "50%", Xlsxrb::NumberFormatter.formatted(0.5, "0%")
  end

  test "format codes and values outside what Excel accepts are formatted as General" do
    assert_equal "1.5", Xlsxrb::NumberFormatter.formatted(1.5, "0.#{"0" * 2000}")
    assert_equal "1.50", Xlsxrb::NumberFormatter.formatted(1.5, "0.00#{" " * 1000}")
    assert_equal "1.#{"0" * 1022}", Xlsxrb::NumberFormatter.formatted(1, "0.#{"0" * 1022}")

    assert_equal "Infinity", Xlsxrb::NumberFormatter.formatted(Float::INFINITY, "yyyy-mm-dd")
    assert_equal "-Infinity", Xlsxrb::NumberFormatter.formatted(-Float::INFINITY, "0.00")
    assert_equal "NaN", Xlsxrb::NumberFormatter.formatted(Float::NAN, "0")
    assert_equal "1000000000000000", Xlsxrb::NumberFormatter.formatted(1e15, "yyyy-mm-dd")
    assert_equal "-5", Xlsxrb::NumberFormatter.formatted(-5, "yyyy-mm-dd")
    assert_equal "2023-03-15", Xlsxrb::NumberFormatter.formatted(45_000, "yyyy-mm-dd")
  end

  test "style indexes outside the style table are read as unstyled" do
    styles = [
      %(<styleSheet #{SML_NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>),
      %(<cellStyleXfs count="1"><xf numFmtId="164"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" xfId="0"/>),
      %(<xf numFmtId="0" xfId="#{"9" * 30}"/><xf numFmtId="0" xfId="-1"/></cellXfs></styleSheet>)
    ].join
    cells = ["0", "1", "2", "9" * 30, "-1"].each_with_index.map { |s, i| %(<c r="#{("A".ord + i).chr}1" s="#{s}"><v>1.5</v></c>) }.join
    rels = [
      %(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">),
      %(<Relationship Id="rId1" Type="#{REL_TYPE}/worksheet" Target="worksheets/sheet1.xml"/>),
      %(<Relationship Id="rId2" Type="#{REL_TYPE}/sharedStrings" Target="sharedStrings.xml"/>),
      %(<Relationship Id="rId3" Type="#{REL_TYPE}/styles" Target="styles.xml"/></Relationships>)
    ].join
    bytes = workbook_bytes(sheet: sheet_xml(%(<row r="1">#{cells}</row>)), "xl/styles.xml" => styles, "xl/_rels/workbook.xml.rels" => rels)

    # The first style takes its format from its parent; the others name no style or no parent.
    expected = ["1.50", "1.5", "1.5", "1.5", "1.5"]
    assert_equal(expected, first_stream_sheet(bytes) { |sheet| sheet.each_row.first.formatted_values })
    assert_equal expected, Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.first.cells.map(&:formatted_value)
  end

  test "bytes that are not UTF-8 are read as U+FFFD" do
    cells = %(<c r="A1" t="inlineStr"><is><t>a\xFFb</t></is></c><c r="B1" t="str"><f>"\xFF"</f><v>\xFE</v></c><c r="C1" t="s"><v>0</v></c>)
    bytes = workbook_bytes(
      sheet: sheet_xml(%(<row r="1">#{cells}</row>), before: %(<dimension ref="A1:C1"/>)).b,
      "xl/sharedStrings.xml" => %(<sst #{SML_NS}><si><t>\xC3</t></si></sst>).b
    )
    expected = ["a�b", "�", "�"]

    assert_equal(["A1:C1", expected], first_stream_sheet(bytes) { |sheet| [sheet.dimension, sheet.each_row.first.values] })
    loaded = Xlsxrb.load(StringIO.new(bytes)).sheets.first.rows.first.cells
    assert_equal expected, loaded.map(&:value)
    assert_equal "\"�\"", loaded[1].formula.to_s
    assert_nothing_raised { Xlsxrb.write(StringIO.new, Xlsxrb.load(StringIO.new(bytes))) }

    # Outside element content the part is not well-formed, which is a ParseError at most.
    damaged = workbook_bytes("xl/_rels/workbook.xml.rels" => %(<Relationships \xFF/>).b, "xl/workbook.xml" => %(<workbook \xFF="1"/>).b)
    [-> { Xlsxrb.load(StringIO.new(damaged)) }, -> { Xlsxrb.read(StringIO.new(damaged)) { |sheet| sheet.each_row.to_a } }].each do |reader|
      reader.call
    rescue Xlsxrb::Error
      nil
    end
  end

  test "damaged parts raise no error other than Xlsxrb::Error" do
    styles = [
      %(<styleSheet #{SML_NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>),
      %(<cellStyleXfs count="1"><xf numFmtId="0"/></cellStyleXfs>),
      %(<cellXfs count="2"><xf numFmtId="0" xfId="0"/><xf numFmtId="164" xfId="0"/></cellXfs></styleSheet>)
    ].join
    rows = %(<row r="1" ht="20"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>45000</v></c><c r="C1" t="b"><v>1</v></c></row>) +
           %(<row r="2"><c r="A2" t="inlineStr"><is><t>x</t></is></c><c r="B2"><f>A1+1</f><v>2</v></c><c r="C2" t="d"><v>2024-01-02T03:04:05</v></c></row>)
    after = %(<mergeCells count="1"><mergeCell ref="A5:B6"/></mergeCells><hyperlinks><hyperlink ref="A1" location="S!A2"/></hyperlinks>)
    parts = {
      "xl/styles.xml" => styles,
      "xl/sharedStrings.xml" => %(<sst #{SML_NS}><si><t>a</t></si></sst>),
      "xl/workbook.xml" => %(<workbook #{SML_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>),
      "xl/worksheets/sheet1.xml" => sheet_xml(rows, before: %(<dimension ref="A1:C2"/><cols><col min="1" max="2" width="12"/></cols>), after: after)
    }
    replacements = ["-1", "0", "9" * 25, "1e999", '"', ">", "<", "&", "\xFF".b, ""]
    random = Random.new(20_261_117)

    400.times do |round|
      name = parts.keys.sample(random: random)
      part = parts[name].b
      position = random.rand(part.bytesize)
      part[position, 1 + random.rand(8)] = replacements.sample(random: random).b
      bytes = workbook_bytes(parts.merge(name => part))
      begin
        within(10, "round #{round}") do
          Xlsxrb.read(StringIO.new(bytes)) do |sheet|
            sheet.dimension
            sheet.each_row(&:formatted_values)
          end
          Xlsxrb.load(StringIO.new(bytes)).sheets.each { |sheet| sheet.rows.each { |row| row.cells.each(&:formatted_value) } }
        end
      rescue Xlsxrb::Error
        next
      rescue StandardError => e
        flunk "round #{round} damaged #{name} at #{position}: #{e.class}: #{e.message}"
      end
    end
  end

  # A number of a point is the place in the list of cached values, so one point can ask for a list of any length.
  test "a chart cache does not grow with the number of a point" do
    point = ->(index, value) { %(<c:pt idx="#{index}"><c:v>#{value}</c:v></c:pt>) }
    cache = lambda do |*points|
      book = Xlsxrb.load(StringIO.new(workbook_with_chart("S!$A$1:$A$9", points.map { |index, value| point[index, value] }.join)))
      book.sheet(0).charts.first.series.first.to_h[:values_cache]
    end
    assert_equal(%w[a b], cache[[0, "a"], [3_000_000_000, "x"], [-1, "x"], [10**20, "x"], [1, "b"]])
    assert_equal(["a", nil, nil, "b"], cache[[0, "a"], [3, "b"]])
    assert_equal(65_537, cache[[0, "a"], [65_536, "b"]].size)
    assert_equal(65_538, cache[[0, "a"], [65_537, "b"]].size)
    assert_equal(1, cache[[0, "a"], [65_539, "b"]].size)
    # The empty places add up, and each point allows one more.
    assert_equal([40_001, 40_001], [cache[[40_000, "a"], [70_000, "b"]].size, cache[[40_000, "a"], [10, "c"], [70_000, "b"]].size])
  end

  test "a chart cache is written from the cells of a sheet, not from the size of the range" do
    written = lambda do |formula|
      book = Xlsxrb.load(StringIO.new(workbook_with_chart(formula, "")))
      bytes = Xlsxrb.write(without_kept_parts(book))
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry("xl/charts/chart1.xml") }[%r{<c:ptCount.*(?=</c:numCache>)}]
    end
    start = Process.clock_gettime(Process::CLOCK_MONOTONIC)
    assert_nil(written["S!$A$1:$XFD$1048576"])
    assert_equal('<c:ptCount val="2097152"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="5"><c:v>7</c:v></c:pt>', written["S!$A$1:$B$1048576"])
    assert_operator(Process.clock_gettime(Process::CLOCK_MONOTONIC) - start, :<, 1.0) unless defined?(RBS::Test)
    # A range of no more cells than the sheet has, one cell, a reversed range, and a whole column.
    assert_equal('<c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt>', written["S!$B$3"])
    assert_equal('<c:ptCount val="2"/><c:pt idx="1"><c:v>7</c:v></c:pt>', written["S!$B$2:$B$3"])
    assert_equal('<c:ptCount val="4"/><c:pt idx="3"><c:v>7</c:v></c:pt>', written["S!$A$2:$B$3"])
    assert_equal(['<c:ptCount val="0"/>', '<c:ptCount val="1"/>'], [written["S!$B$3:$A$1"], written["S!$A:$A"]])
    assert_equal('<c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt>', written["S!$A$1:"])
  end

  test "one long rich text that many cells share is read, checked, and written once" do
    omit "Time limits do not hold under RBS runtime checks, which wrap every method call" if defined?(RBS::Test)

    rich = Xlsxrb::Elements::RichText.new(runs: Array.new(2000) { { text: "a", font: { bold: true } } })
    within(10, "a stream") do
      @shared = Xlsxrb.write { |w| w.sheet("S") { |s| 4000.times { s.row([rich]) } } }
    end
    loaded = within(10, "load") { Xlsxrb.load(StringIO.new(@shared)) }
    assert(within(10, "valid?") { loaded.valid? })
    written = within(10, "write") { Xlsxrb.write(loaded) }
    assert_equal([rich, rich.to_s], Xlsxrb.load(StringIO.new(written))[0]["A4000"].then { |cell| [cell.value, cell.raw_value] })
  end

  test "a long text in place of a cell reference is refused in no time" do
    ["A" * 200_000, "#{"A" * 200_000}1", "A#{"1" * 200_000}"].each do |text|
      within(1, "a reference") { assert_nil(Xlsxrb::Elements::Cell._parse_ref(text)) }
    end
    within(1, "a column") { assert_raise(ArgumentError) { Xlsxrb::Elements::Cell._column_index("A" * 200_000) } }
  end

  test "print areas and titles of many sheets are found in time proportional to the sheets" do
    omit "RBS runtime checks take longer than the limit of this test" if defined?(RBS::Test)
    file = Xlsxrb.write do |w|
      1500.times do |i|
        w.sheet("S#{i}") do |s|
          s.print_area = "A1:B2"
          s.print_titles(rows: "1:1")
          s.row([1])
        end
      end
    end
    loaded = within(10, "load") { Xlsxrb.load(StringIO.new(file)) }
    again = within(10, "write") { Xlsxrb.write(loaded) }
    [loaded, Xlsxrb.load(StringIO.new(again))].each do |workbook|
      assert(workbook.sheets.all? { |sheet| sheet.print_area == "A1:B2" && sheet.print_titles.rows == "1:1" })
    end
  end

  private

  # Runs the block within a time limit. The limit does not hold under RBS runtime checks, which wrap every method call.
  def within(seconds, label, &)
    return yield if defined?(RBS::Test)

    Timeout.timeout(seconds, Timeout::Error, "#{label} took more than #{seconds} s", &)
  end

  # The result of the block for the first sheet of a streaming read. A sheet is read inside the block of Xlsxrb.read.
  def first_stream_sheet(bytes)
    results = []
    Xlsxrb.read(StringIO.new(bytes)) { |sheet| results << yield(sheet) if results.empty? }
    results.first
  end

  def workbook_with_chart(formula, points)
    chart = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:val><c:numRef><c:f>#{formula}</c:f><c:numCache>#{points}</c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"
    drawing = "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"#{REL_TYPE}\"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:row>5</xdr:row></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId1\"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>"
    rels = ->(type, target) { %(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="#{REL_TYPE}/#{type}" Target="#{target}"/></Relationships>) }
    workbook_bytes(
      sheet: sheet_xml('<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="B3"><v>7</v></c></row>', after: '<drawing r:id="rId1"/>'),
      "xl/worksheets/_rels/sheet1.xml.rels" => rels["drawing", "../drawings/drawing1.xml"],
      "xl/drawings/drawing1.xml" => drawing, "xl/drawings/_rels/drawing1.xml.rels" => rels["chart", "../charts/chart1.xml"], "xl/charts/chart1.xml" => chart
    )
  end

  def sheet_xml(rows, before: "", after: "")
    %(<worksheet #{SML_NS}>#{before}<sheetData>#{rows}</sheetData>#{after}</worksheet>)
  end

  # A minimal workbook with one sheet named S and one shared string, "a".
  def workbook_bytes(parts = {})
    parts = parts.dup
    sheet = parts.delete(:sheet) || sheet_xml(%(<row r="1"><c r="A1"><v>1</v></c></row>))
    rels = %(<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>)
    defaults = {
      "[Content_Types].xml" => '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
      "_rels/.rels" => format(rels, %(<Relationship Id="rId1" Type="#{REL_TYPE}/officeDocument" Target="xl/workbook.xml"/>)),
      "xl/workbook.xml" => %(<workbook #{SML_NS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>),
      "xl/_rels/workbook.xml.rels" => format(
        rels,
        %(<Relationship Id="rId1" Type="#{REL_TYPE}/worksheet" Target="worksheets/sheet1.xml"/>) +
        %(<Relationship Id="rId2" Type="#{REL_TYPE}/sharedStrings" Target="sharedStrings.xml"/>)
      ),
      "xl/sharedStrings.xml" => %(<sst #{SML_NS}><si><t>a</t></si></sst>),
      "xl/worksheets/sheet1.xml" => sheet
    }
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |zip|
      defaults.merge(parts).each { |name, content| zip.add_binary_entry(name, content.b) }
    end
    io.string
  end
end
