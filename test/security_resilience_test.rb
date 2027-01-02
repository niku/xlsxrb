# frozen_string_literal: true

require "test_helper"
require "prism"
require "timeout"

class SecurityResilienceTest < Test::Unit::TestCase
  # Helper to assert regex matching finishes within a strict time limit (tens of ms).
  # The time is measured on the clock, and the other test processes on the machine can add to it,
  # so an attempt over the limit is repeated and the fastest of three attempts is compared.
  # Backtracking slows every attempt, so it still fails.
  # RBS runtime checks wrap every method of the library, so a block with +library_calls: true+ has no limit under them.
  def assert_redos_resistant(label, max_duration: 0.1, library_calls: false, &block)
    return yield if library_calls && defined?(RBS::Test)

    elapsed = Array.new(3) do
      t0 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      begin
        Timeout.timeout(max_duration, &block)
      rescue Timeout::Error
        nil
      end
      attempt = Process.clock_gettime(Process::CLOCK_MONOTONIC) - t0
      break [attempt] if attempt < max_duration

      attempt
    end.min
    assert_operator elapsed, :<, max_duration, "#{label} took #{elapsed.round(4)}s in the fastest of 3 attempts, exceeding #{max_duration}s (possible ReDoS)"
  end

  # The scan for the names of sheets, on input that fills each of its alternatives or breaks off in it.
  def test_sheet_reference_scan_redos_resistance
    ["'", '"', "[", "[[", "[']", "#", "!", "$", "A", "A:", "a'!", "x!x:", "ab:", "''", "\u30C7", "[a]", "'a'"].each do |text|
      ["", "!", "'!", "]!"].each do |last|
        formula = "Sheet1!A1+#{text * (10_000 / text.size)}#{last}"
        assert_redos_resistant("SheetReferences #{text.inspect}, #{last.inspect}", library_calls: true) { Xlsxrb::Ooxml::SheetReferences.renamed(formula) { "New" } }
      end
    end
    link = Xlsxrb::Ooxml::KeptParts::Anchor.const_get(:TEXT_LINK)
    ["<xdr:sp ", "<sp a", "<sp textlink", "<sp a=''", "<sp textlink=\"", "<sp \t"].each do |text|
      assert_redos_resistant("Anchor #{text.inspect}") { (text * 2_000).gsub(link, "") }
      assert_redos_resistant("Anchor #{text.inspect}, one tag") { "<sp #{text.delete_prefix("<sp ") * 5_000}".gsub(link, "") }
    end
  end

  # 1. ReDoS audit on WorksheetParser cell regular expressions
  def test_worksheet_parser_cell_fast_re_redos_resistance
    matches = 0
    # Unclosed cell tag with 20,000 characters of attributes
    malicious_unclosed = "<c r=\"A1\" #{'s="1" ' * 2000} t=\"s\""
    assert_redos_resistant("CELL_FAST_RE unclosed attributes") do
      malicious_unclosed.scan(Xlsxrb::Ooxml::WorksheetParser::CELL_FAST_RE) { |*m| matches += m.size }
    end

    # Unclosed inner value tag with 20,000 characters
    malicious_inner = "<c r=\"A1\"><v>#{"9" * 20_000}"
    assert_redos_resistant("CELL_FAST_RE unclosed value tag") do
      malicious_inner.scan(Xlsxrb::Ooxml::WorksheetParser::CELL_FAST_RE) { |*m| matches += m.size }
    end

    # Unclosed inlineStr tag
    malicious_is = "<c r=\"A1\" t=\"inlineStr\"><is><t>#{"A" * 20_000}"
    assert_redos_resistant("CELL_FAST_RE unclosed is/t tag") do
      malicious_is.scan(Xlsxrb::Ooxml::WorksheetParser::CELL_FAST_RE) { |*m| matches += m.size }
    end
    assert_operator matches, :>=, 0
  end

  def test_worksheet_parser_cell_generic_re_redos_resistance
    matches = 0
    malicious_unclosed = "<c #{'custom="val" ' * 2000} r=\"A1\""
    assert_redos_resistant("CELL_GENERIC_RE unclosed tag") do
      malicious_unclosed.scan(Xlsxrb::Ooxml::WorksheetParser::CELL_GENERIC_RE) { |*m| matches += m.size }
    end

    malicious_f = "<c r=\"A1\"><f>#{"SUM(" * 3000}"
    assert_redos_resistant("CELL_GENERIC_RE unclosed formula tag") do
      malicious_f.scan(Xlsxrb::Ooxml::WorksheetParser::CELL_GENERIC_RE) { |*m| matches += m.size }
    end
    assert_operator matches, :>=, 0
  end

  # 2. ReDoS audit on NumberFormatter patterns
  def test_number_formatter_redos_resistance
    # Deeply nested bracket syntax
    nested_brackets = "#{"[" * 5000}Red#{"ready" * 1000}"
    assert_redos_resistant("NumberFormatter nested brackets", library_calls: true) do
      Xlsxrb::NumberFormatter.formatted(123.45, nested_brackets)
    end

    # Extremely long format code with repeated zeroes and scientific notations
    long_zeros = "0.#{"0" * 20_000}E+00"
    assert_redos_resistant("NumberFormatter long scientific format", library_calls: true) do
      Xlsxrb::NumberFormatter.formatted(123.45, long_zeros)
    end

    # Repeated escaped characters
    long_escapes = "#{"\\$" * 10_000}#,##0.00"
    assert_redos_resistant("NumberFormatter long escaped prefix", library_calls: true) do
      Xlsxrb::NumberFormatter.formatted(42, long_escapes)
    end
  end

  # 3. ReDoS audit on XML Builder escaping / unescaping
  def test_xml_builder_escape_and_unescape_redos_resistance
    # Long strings with unclosed entity candidates
    unclosed_entities = "&" * 50_000
    assert_redos_resistant("XmlBuilder.unescape repetitive ampersands", library_calls: true) do
      Xlsxrb::Ooxml::XmlBuilder.unescape(unclosed_entities)
    end

    # Huge mixed content
    large_special_chars = ("<>&\"'abc" * 10_000)
    assert_redos_resistant("XmlBuilder.escape large mixed special characters", library_calls: true) do
      Xlsxrb::Ooxml::XmlBuilder.escape(large_special_chars)
    end
  end

  # 4. ReDoS audit on Relationships scanning
  def test_relationship_tag_scanning_redos_resistance
    matches = 0
    malicious_rel = "<Relationship #{'Id="rId" ' * 3000}"
    assert_redos_resistant("Relationships scanning unclosed tag") do
      malicious_rel.scan(%r{<Relationship\b([^>]*)/?>}) { |*m| matches += m.size }
    end
    assert_operator matches, :>=, 0
  end

  # 5. Coordinate patterns ReDoS audit
  def test_coordinate_address_pattern_redos_resistance
    long_coord = ("A" * 10_000) + ("9" * 10_000)
    assert_redos_resistant("CELL_ADDRESS_PATTERN with 20k characters") do
      Xlsxrb::Ooxml::Writer::CELL_ADDRESS_PATTERN.match(long_coord)
    end
  end

  # 6. Formula injection mitigation test (leading formula characters escaping)
  def test_formula_injection_defense
    formula_values = [
      "=cmd|'/c calc'!A1",
      "+10+20",
      "-10-20",
      "@SUM(1,2)"
    ]

    Tempfile.create(["formula_injection", ".xlsx"]) do |f|
      Xlsxrb.write(f.path) do |w|
        w.sheet("Sheet1") do |s|
          formula_values.each do |val|
            s.row([val])
          end
        end
      end

      # Strings are always written as text cells, never as formulas, so Excel shows them
      # verbatim and does not evaluate command prefixes.
      sheet_xml = Xlsxrb::Ooxml::ZipReader.open(f.path).read_entry("xl/worksheets/sheet1.xml")
      assert_not_match(/<f[ >]/, sheet_xml)
      assert_equal(formula_values.size, sheet_xml.scan(' t="s"').size)

      wb = Xlsxrb.load(f.path)
      rows = wb.sheets[0].rows
      formula_values.each_with_index do |expected, idx|
        assert_equal expected, rows[idx].cells[0].value
      end
    end
  end

  # 7. Loading xlsxrb must not loosen REXML entity expansion limits set by the application
  def test_require_preserves_rexml_entity_expansion_limits
    script = <<~RUBY
      require "rexml/document"
      REXML::Security.entity_expansion_limit = 0
      REXML::Security.entity_expansion_text_limit = 512
      require "xlsxrb"
      print REXML::Security.entity_expansion_limit, ",", REXML::Security.entity_expansion_text_limit
      REXML::Security.entity_expansion_limit = 3
      print ",", REXML::Security.entity_expansion_limit
    RUBY
    lib_dir = File.expand_path("../lib", __dir__)
    stdout, stderr, status = Open3.capture3(RbConfig.ruby, "-I", lib_dir, "-e", script)
    assert_true status.success?, stderr
    assert_equal "0,512,3", stdout
  end

  # Values that reach attribute values, relationship targets, and ZIP entry names.
  ATTRIBUTE_BREAKOUT = '1" injected="1"><injected/><x y="'

  def test_image_extension_cannot_reach_entry_names_or_relationships
    png = "\x89PNG\r\n\x1A\n".b + ("\x00" * 16)
    jpeg = "\xFF\xD8\xFF\xE0".b + ("\x00" * 16)
    ["png/../../../evil", 'png"/><Relationship Id="rId9" Target="file:///x" TargetMode="External', "p\u0001g", ""].each do |ext|
      error = assert_raise(ArgumentError, ext.inspect) do
        write_both_modes { |sheet| sheet.image(png, extension: ext) }
      end
      assert_match(/Invalid image extension/, error.message)

      assert_raise(ArgumentError, ext.inspect) do
        Xlsxrb.write(StringIO.new) do |w|
          w.sheet("S") do |sheet|
            sheet.background_image = { data: png, extension: ext }
            sheet.row([1])
          end
        end
      end
    end

    write_both_modes { |sheet| sheet.image(jpeg, extension: "jpeg") }.each do |bytes|
      assert_include entry_names(bytes), "xl/media/image1.jpeg"
    end
  end

  def test_zip_writer_rejects_entry_names_that_escape_the_extraction_directory
    ["../evil", "/etc/passwd", "xl/../../evil", "xl/media/..", "xl\\media\\a.png", "xl/a\u0000.xml", "xl/a\n.xml", ""].each do |name|
      Xlsxrb::Ooxml::ZipWriter.open(StringIO.new) do |zip|
        assert_raise(Xlsxrb::ZipError, name.inspect) { zip.add_entry(name, "x") }
        assert_raise(Xlsxrb::ZipError, name.inspect) { zip.add_binary_entry(name, "x") }
        assert_raise(Xlsxrb::ZipError, name.inspect) { zip.start_entry(name) }
        assert_raise(Xlsxrb::ZipError, name.inspect) do
          zip.copy_raw_entry(name, StringIO.new("x"), data_offset: 0, compressed_size: 1, uncompressed_size: 1, crc32: 0, method: 0)
        end
      end
    end

    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |zip|
      zip.add_entry("[Content_Types].xml", "x")
      zip.add_entry("xl/a..b/c...xml", "x")
    end
    assert_equal ["[Content_Types].xml", "xl/a..b/c...xml"], entry_names(io.string)
  end

  def test_formula_attributes_are_escaped
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_raise(ArgumentError) { Xlsxrb.array_formula("1+1", ref: ATTRIBUTE_BREAKOUT) }
    assert_raise(ArgumentError) { Xlsxrb.shared_formula("1+1", shared_index: ATTRIBUTE_BREAKOUT, ref: "A2:A3") }
    shared = loaded_object(Xlsxrb::Elements::Formula, expression: "1+1", type: :shared, shared_index: ATTRIBUTE_BREAKOUT, ref: "A2:A3")
    files = write_both_modes do |sheet|
      sheet.row([Xlsxrb.array_formula("1+1", ref: "A1:C1")])
      sheet.row([shared])
      sheet.row([Xlsxrb::Elements::Formula.new(expression: "1+1", type: :array, ref: ATTRIBUTE_BREAKOUT)])
    end
    files.each do |bytes|
      doc = REXML::Document.new(read_part(bytes, "xl/worksheets/sheet1.xml"))
      formulas = REXML::XPath.match(doc, "//*[local-name()='f']")

      assert_equal 3, formulas.size
      assert_equal "A1:C1", formulas[0].attributes["ref"]
      assert_equal ATTRIBUTE_BREAKOUT, formulas[1].attributes["si"]
      assert_equal ATTRIBUTE_BREAKOUT, formulas[2].attributes["ref"]
      assert_empty REXML::XPath.match(doc, "//*[local-name()='injected'] | //@injected")
    end
  end

  def test_hash_cell_ref_and_type_are_escaped
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.write_row(0, [{ value: 1, column_index: 0, ref: ATTRIBUTE_BREAKOUT }])
    writer.write_row(1, [{ value: 1, column_index: 0, type: ATTRIBUTE_BREAKOUT }])
    writer.finish
    doc = REXML::Document.new(io.string)
    cells = REXML::XPath.match(doc, "//*[local-name()='c']")

    assert_equal 2, cells.size
    assert_equal ATTRIBUTE_BREAKOUT, cells[0].attributes["r"]
    assert_equal ATTRIBUTE_BREAKOUT, cells[1].attributes["t"]
    assert_empty REXML::XPath.match(doc, "//*[local-name()='injected'] | //@injected")
  end

  def test_style_ids_from_a_style_map_are_written_only_as_integers
    style_map = { "bold" => ATTRIBUTE_BREAKOUT, "__xlsxrb_time" => ATTRIBUTE_BREAKOUT, "__xlsxrb_date" => ATTRIBUTE_BREAKOUT }
    time = Time.utc(2026, 1, 2, 3, 4, 5)
    date = Date.new(2026, 1, 2)
    io = StringIO.new
    writer = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    writer.write_row_values(0, [time, date, 1], style_map: style_map)
    writer.write_row_values(1, [time, date, 1, "x", nil], styles: "bold", style_map: style_map)
    writer.write_row_values(2, [time, date, 1], styles: [nil, nil, "bold"], style_map: style_map, attrs: { style_index: "bold" })
    writer.write_row(3, [{ value: 1, column_index: 0, style_index: ATTRIBUTE_BREAKOUT }], attrs: { style_index: ATTRIBUTE_BREAKOUT })
    # Each style of a date, and the other values that have their style from the row, with a style that a caller resolves.
    time_like = Class.new { %i[year month day hour min sec utc_offset].each { |name| define_method(name) { Time.utc(2026).public_send(name) } } && define_method(:is_a?) { |type| type == Time || super(type) } }.new
    values = [time, date, time_like, Xlsxrb.formula("A1", cached_value: date), 1, 1.5, "x", :x, true, nil]
    writer.date_style_resolver = ->(*) { ATTRIBUTE_BREAKOUT }
    writer.write_row_values(4, values, style_map: style_map)
    writer.write_row_values(5, values, styles: values.map { "bold" }, style_map: style_map, attrs: { style_index: "bold" })
    writer.finish
    doc = REXML::Document.new(io.string)

    assert_equal 6, REXML::XPath.match(doc, "//*[local-name()='row']").size
    assert_empty REXML::XPath.match(doc, "//@s")
    assert_empty REXML::XPath.match(doc, "//*[local-name()='injected'] | //@injected")
  end

  # Builders accept only an Integer outline level. A workbook assembled from Elements objects
  # can still carry any value to the writer, which escapes it.
  def test_row_outline_level_is_rejected_by_builders_and_escaped_from_elements
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    message = "Invalid outline_level: #{ATTRIBUTE_BREAKOUT.inspect} (expected an Integer in 0..7)"
    assert_raise(ArgumentError.new(message)) { Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1], outline_level: ATTRIBUTE_BREAKOUT) } } }
    assert_raise(ArgumentError.new(message)) { Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.row([1], outline_level: ATTRIBUTE_BREAKOUT) } } }

    workbook = Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }
    sheet = workbook.sheets.first
    assembled = workbook.with(sheets: [sheet.with(rows: [sheet.rows.first.with(outline_level: ATTRIBUTE_BREAKOUT)])])
    io = StringIO.new
    Xlsxrb.write(io, assembled)
    doc = REXML::Document.new(read_part(io.string, "xl/worksheets/sheet1.xml"))
    row = REXML::XPath.first(doc, "//*[local-name()='row']")

    assert_equal ATTRIBUTE_BREAKOUT, row.attributes["outlineLevel"]
    assert_nil row.attributes["injected"]
  end

  def test_threaded_comment_attributes_are_escaped
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    assert_rejected("threaded_comment parent_id: takes the GUID of the comment that it answers, got #{ATTRIBUTE_BREAKOUT.inspect}") { |s| s.threaded_comment("A1", "hi", parent_id: ATTRIBUTE_BREAKOUT) }
    assert_rejected("threaded_comment created: takes a Time, a Date, or a String in ISO 8601, got #{ATTRIBUTE_BREAKOUT.inspect}") { |s| s.threaded_comment("A1", "hi", created: ATTRIBUTE_BREAKOUT) }

    # A workbook assembled from Elements objects can still carry any value to the writer.
    workbook = Xlsxrb.build { |b| b.sheet("S") { |s| s.row([1]) } }
    thread = Xlsxrb::Elements::ThreadedComment.new(ref: "A1", text: "hi", id: ATTRIBUTE_BREAKOUT, parent_id: ATTRIBUTE_BREAKOUT)
    bytes = Xlsxrb.write(workbook.with(sheets: [workbook.sheets.first.with(threaded_comments: [thread])]))
    doc = REXML::Document.new(read_part(bytes, "xl/threadedComments/threadedComment1.xml"))
    comment = REXML::XPath.first(doc, "//*[local-name()='threadedComment']")

    assert_include comment.attributes["id"].downcase, "<injected/>"
    assert_include comment.attributes["parentId"].downcase, "<injected/>"
    assert_nil comment.attributes["injected"]
    assert_empty REXML::XPath.match(doc, "//*[local-name()='injected']")
  end

  def test_option_values_cannot_add_attributes_or_elements
    attack = ATTRIBUTE_BREAKOUT
    font = { size: attack, underline: attack, vertical_align: attack, scheme: attack }
    # The signature of Elements::Font takes an Integer for family, which RBS runtime checks enforce.
    font[:family] = attack unless defined?(RBS::Test)
    font = loaded_object(Xlsxrb::Elements::Font, **font)
    writers = {
      "streamed" => ->(io, &block) { Xlsxrb.write(io, &block) },
      "built" => ->(io, &block) { Xlsxrb.write(io, Xlsxrb.build(&block)) }
    }
    writers.each do |label, write|
      io = StringIO.new
      write.call(io) do |w|
        w.custom_property("Count", 42, type: :integer)
        w.custom_property("Ratio", 1.5, type: :float)
        w.custom_property("When", Time.utc(2026, 1, 2), type: :date)
        w.custom_property(attack, attack, link_target: attack)
        w.sheet("S") do |s|
          s.row(%w[Region Sales])
          s.row(["East", 1])
          s.row([Xlsxrb.rich_text(Xlsxrb::Elements::RichTextRun.new(text: "a", font: font), { text: "b", font: { color: { theme: 1 } } }, { text: "c", font: { color: { indexed: 2 } } })])
          s.chart(type: :pie, from_column: 3, from_row: 0, to_column: 8, to_row: 12,
                  series: [{ categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2", data_points: [{ index: 0, fill: { color: "4F81BD" } }] }])
          s.pivot_table("A1:B2", field_names: %w[Region Sales], row_fields: ["Region"],
                                 data_fields: [{ field: "Sales", name: attack, subtotal: :sum }], destination: "D1", name: "P")
        end
      end
      assert_raise(ArgumentError, label) do
        write.call(StringIO.new) do |w|
          w.sheet("S") do |s|
            s.row(%w[Region Sales])
            s.row(["East", 1])
            s.pivot_table(attack, field_names: %w[Region Sales], row_fields: ["Region"],
                                  data_fields: [{ field: "Sales", name: "Total", subtotal: :sum }], destination: attack, name: "P")
          end
        end
      end
      xml_parts = entry_names(io.string).grep(/\.(xml|rels|vml)\z/)

      assert_include xml_parts, "docProps/custom.xml", label
      assert_include xml_parts, "xl/charts/chart1.xml", label
      assert_include xml_parts, "xl/pivotTables/pivotTable1.xml", label
      xml_parts.each do |name|
        doc = REXML::Document.new(read_part(io.string, name))

        assert_empty REXML::XPath.match(doc, "//*[local-name()='injected'] | //@injected"), "#{label}: #{name}"
      end
    end
  end

  def test_values_written_as_element_names_are_checked
    series = { categories: "S!$A$1:$B$1", values: "S!$A$2:$B$2" }
    injected = "barChart><injected/></c:barChart><c:barChart"

    # DSL chart helpers reject unknown or injected chart and series types at the boundary.
    assert_raise(ArgumentError) do
      write_both_modes { |sheet| sheet.chart(type: :bar, series: [series.merge(type: injected)]) }
    end
    assert_raise(ArgumentError) do
      write_both_modes { |sheet| sheet.chart(type: injected, series: [series]) }
    end
    # An Elements::Chart constructed with a non-canonical type still falls back safely in XML writers.
    wb = Xlsxrb::Elements::Workbook.new(
      sheets: [
        Xlsxrb::Elements::Worksheet.new(
          name: "S",
          rows: [Xlsxrb::Elements::Row.new(index: 0, cells: [Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1)])],
          charts: [Xlsxrb::Elements::Chart.new(type: injected, series: [series])]
        )
      ]
    )
    chart = REXML::Document.new(read_part(Xlsxrb.write(wb), "xl/charts/chart1.xml"))
    assert_empty REXML::XPath.match(chart, "//injected")
    assert_equal 1, REXML::XPath.match(chart, "//c:barChart").size

    # Known symbol series types and lower-level Elements element-name types render cleanly.
    write_both_modes { |sheet| sheet.chart(type: :combo, series: [series.merge(type: :line), series.merge(type: :bar)]) }.each do |bytes|
      combo_chart = REXML::Document.new(read_part(bytes, "xl/charts/chart1.xml"))
      assert_equal([1, 1], ["//c:lineChart", "//c:barChart"].map { |path| REXML::XPath.match(combo_chart, path).size })
    end
  end

  def test_background_image_string_is_never_read_as_a_path
    png = "\x89PNG\r\n\x1A\n".b + ("\x00" * 16)
    Tempfile.create(["secret", ".png"]) do |secret|
      secret.binmode
      secret.write(png)
      secret.close

      assert_raise(ArgumentError) do
        write_both_modes { |sheet| sheet.background_image = secret.path }
      end
      assert_raise(ArgumentError) do
        write_both_modes { |sheet| sheet.image(secret.path) }
      end
      assert_raise(ArgumentError) do
        write_both_modes { |sheet| sheet.header_footer_image(secret.path, position: :left_header) }
      end
    end
  end

  def test_shape_color_transforms_are_checked
    write = lambda do |transforms|
      writer = Xlsxrb::Ooxml::Writer.new
      writer.add_shape(preset: "rect", fill_color: "FF0000", fill_color_transforms: transforms)
      Tempfile.create(["transforms", ".xlsx"]) do |file|
        writer.write(file.path)
        File.binread(file.path)
      end
    end

    assert_raise_with_message(ArgumentError, /Unknown color transform/) { write.call([{ type: "tint/><injected/><a:tint", val: 1 }]) }
    drawing = REXML::Document.new(read_part(write.call([{ type: "lumMod", val: ATTRIBUTE_BREAKOUT }]), "xl/drawings/drawing1.xml"))
    assert_empty REXML::XPath.match(drawing, "//injected")
    assert_equal([ATTRIBUTE_BREAKOUT], REXML::XPath.match(drawing, "//a:lumMod").map { |element| element.attributes["val"] })
  end

  def test_element_content_values_are_escaped
    payload = "1</v><injected/>"
    # The constructor of a formula rejects a Symbol. The writer still escapes a cached value
    # of a kind it does not know, so the formula is made without the constructor.
    unchecked = Xlsxrb::Elements::Formula.allocate
    unchecked.instance_variable_set(:@expression, "1")
    unchecked.instance_variable_set(:@cached_value, :"1</v><injected/>")

    files = write_both_modes do |sheet|
      sheet.style(:styled, bold: true)
      sheet.row([Xlsxrb.formula("1", cached_value: payload), Xlsxrb::Elements::Formula.new(expression: "1", cached_value: payload)])
      sheet.row([Xlsxrb.formula("1", cached_value: payload), Xlsxrb::Elements::Formula.new(expression: "1", cached_value: payload)], cell_styles: :styled)
    end
    files.each do |bytes|
      sheet_doc = REXML::Document.new(read_part(bytes, "xl/worksheets/sheet1.xml"))
      assert_empty REXML::XPath.match(sheet_doc, "//*[local-name()='injected']")
      assert_equal Array.new(4, payload), REXML::XPath.match(sheet_doc, "//*[local-name()='v']").map(&:text)
    end

    io = StringIO.new
    ws = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    ws.write_row(0, [
                   { ref: "A1", value: payload, type: "str" },
                   { ref: "B1", value: payload, type: "e" }
                 ])
    ws.write_row_values(1, [unchecked])
    ws.write_row_values(2, [unchecked], styles: 0)
    ws.finish
    ws_doc = REXML::Document.new(io.string)
    assert_empty REXML::XPath.match(ws_doc, "//*[local-name()='injected']")
    assert_equal Array.new(4, payload), REXML::XPath.match(ws_doc, "//*[local-name()='v']").map(&:text)

    writer = Xlsxrb::Ooxml::Writer.new
    writer.set_cell("A1", 1)
    writer.add_comment("A1", "note", anchor: [1, "0</x:Anchor><injected/>"])
    writer.app_property(:heading_pairs, [["Worksheets", "1</vt:i4><injected/>"]])
    writer.app_property(:titles_of_parts, ["Sheet1"])
    Tempfile.create(["element_content_escape", ".xlsx"]) do |f|
      writer.write(f.path)
      bytes = File.binread(f.path)

      vml_doc = REXML::Document.new(read_part(bytes, "xl/drawings/vmlDrawing1.vml"))
      assert_empty REXML::XPath.match(vml_doc, "//*[local-name()='injected']")
      assert_equal "1, 0</x:Anchor><injected/>", REXML::XPath.first(vml_doc, "//*[local-name()='Anchor']").text

      app_doc = REXML::Document.new(read_part(bytes, "docProps/app.xml"))
      assert_empty REXML::XPath.match(app_doc, "//*[local-name()='injected']")
      assert_equal "1</vt:i4><injected/>", REXML::XPath.first(app_doc, "//*[local-name()='i4']").text
    end
  end

  def test_hot_path_attribute_and_shared_strings_breakout
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    # The color of a font is an Elements::Color, which holds only checked values.
    font = loaded_object(
      Xlsxrb::Elements::Font,
      underline: ATTRIBUTE_BREAKOUT, vertical_align: ATTRIBUTE_BREAKOUT, size: ATTRIBUTE_BREAKOUT,
      name: ATTRIBUTE_BREAKOUT, family: ATTRIBUTE_BREAKOUT, scheme: ATTRIBUTE_BREAKOUT
    )
    rt_run = Xlsxrb::Elements::RichTextRun.new(text: ATTRIBUTE_BREAKOUT, font: font)
    rt = Xlsxrb::Elements::RichText.new(runs: [rt_run])
    assert_raises(ArgumentError) do
      Xlsxrb.shared_formula("1", shared_index: 0, ref: ATTRIBUTE_BREAKOUT)
    end
    shared_obj = loaded_object(Xlsxrb::Elements::Formula, expression: "1", type: :shared, shared_index: ATTRIBUTE_BREAKOUT, ref: ATTRIBUTE_BREAKOUT)
    row_attrs = { height: ATTRIBUTE_BREAKOUT, outline_level: ATTRIBUTE_BREAKOUT }

    io = StringIO.new
    ws = Xlsxrb::Ooxml::WorksheetWriter.new(io)
    ws.write_row(0, [{ column_index: 0, formula: shared_obj }, { column_index: 1, value: rt }], attrs: row_attrs)
    ws.write_row_values(1, [shared_obj, rt], attrs: row_attrs)
    ws.write_row_values(2, [shared_obj, rt], styles: [0, 0], attrs: row_attrs)
    ws.finish

    ws_doc = REXML::Document.new(io.string)
    assert_empty REXML::XPath.match(ws_doc, "//injected")
    rows = REXML::XPath.match(ws_doc, "//row")
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), rows.map { |r| r.attributes["ht"] })
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), rows.map { |r| r.attributes["outlineLevel"] })
    formulas = REXML::XPath.match(ws_doc, "//f")
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), formulas.map { |f| f.attributes["si"] })
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), formulas.map { |f| f.attributes["ref"] })
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), REXML::XPath.match(ws_doc, "//u").map { |u| u.attributes["val"] })
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), REXML::XPath.match(ws_doc, "//sz").map { |s| s.attributes["val"] })
    assert_equal(Array.new(3, ATTRIBUTE_BREAKOUT), REXML::XPath.match(ws_doc, "//t").map(&:text))

    streamed = StringIO.new
    Xlsxrb.write(streamed) do |wb|
      wb.sheet("S") { |sheet| sheet.row([ATTRIBUTE_BREAKOUT, rt]) }
    end
    sst_doc = REXML::Document.new(read_part(streamed.string, "xl/sharedStrings.xml"))
    assert_empty REXML::XPath.match(sst_doc, "//injected")
    assert_equal [ATTRIBUTE_BREAKOUT, ATTRIBUTE_BREAKOUT], REXML::XPath.match(sst_doc, "//t").map(&:text)
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//u").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//vertAlign").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//sz").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//rFont").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//family").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(sst_doc, "//scheme").attributes["val"]
  end

  def test_xml_builder_attributes_and_text_are_escaped_once
    writer = Xlsxrb::Ooxml::Writer.new

    persons_xml = writer.generate_persons_xml(
      [
        {
          id: ATTRIBUTE_BREAKOUT,
          display_name: ATTRIBUTE_BREAKOUT,
          user_id: ATTRIBUTE_BREAKOUT,
          provider_id: ATTRIBUTE_BREAKOUT
        }
      ]
    )
    refute_includes persons_xml, "&amp;quot;"
    refute_includes persons_xml, "&amp;lt;"
    persons_doc = REXML::Document.new(persons_xml)
    assert_empty REXML::XPath.match(persons_doc, "//*[local-name()='injected']")
    person = REXML::XPath.first(persons_doc, "//*[local-name()='person']")
    assert_equal ATTRIBUTE_BREAKOUT, person.attributes["displayName"]
    assert_equal ATTRIBUTE_BREAKOUT, person.attributes["id"]
    assert_equal ATTRIBUTE_BREAKOUT, person.attributes["userId"]
    assert_equal ATTRIBUTE_BREAKOUT, person.attributes["providerId"]

    drawing_xml = writer.generate_drawing_xml(
      [
        {
          kind: :chart,
          rid_index: 1,
          chart: Xlsxrb::Elements::Chart.new(from_column: 0, from_row: 0, to_column: 5, to_row: 10, frame_macro: ATTRIBUTE_BREAKOUT)
        }
      ]
    )
    refute_includes drawing_xml, "&amp;quot;"
    refute_includes drawing_xml, "&amp;lt;"
    drawing_doc = REXML::Document.new(drawing_xml)
    assert_empty REXML::XPath.match(drawing_doc, "//*[local-name()='injected']")
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(drawing_doc, "//*[local-name()='graphicFrame']").attributes["macro"]

    fill, line = [{ rgb: ATTRIBUTE_BREAKOUT }, { scheme: ATTRIBUTE_BREAKOUT }].map { |color| { color: Xlsxrb::Elements::DrawingColor.new(**color) } }
    series = { name: "S1", fill: Xlsxrb::Elements::DrawingFill.new(**fill), line: Xlsxrb::Elements::DrawingLine.new(**line) }
    chart = Xlsxrb::Elements::Chart.new(type: :bar, title: { text: ATTRIBUTE_BREAKOUT }, series: [series])
    chart_xml = writer.generate_chart_xml(chart)
    refute_includes chart_xml, "&amp;quot;"
    refute_includes chart_xml, "&amp;lt;"
    chart_doc = REXML::Document.new(chart_xml)
    assert_empty REXML::XPath.match(chart_doc, "//*[local-name()='injected']")
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(chart_doc, "//*[local-name()='t']").text
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(chart_doc, "//*[local-name()='srgbClr']").attributes["val"]
    assert_equal ATTRIBUTE_BREAKOUT, REXML::XPath.first(chart_doc, "//*[local-name()='schemeClr']").attributes["val"]
  end

  HOT_PATH_STRING_WRITERS = [
    "lib/xlsxrb/ooxml/worksheet_writer.rb",
    "lib/xlsxrb/ooxml/workbook_writer.rb"
  ].freeze
  RAW_XML_START_TAG = %r{<[a-zA-Z_][\w:.-]*[\s>/]}

  # Values that the string-concatenating hot-path writers put in an attribute without
  # escaping them, by file, each with the reason it cannot hold a character that needs
  # escaping. All other XML writers build XML through XmlBuilder and may not construct raw
  # attributes at all.
  UNESCAPED_ATTRIBUTE_VALUES = {
    "lib/xlsxrb/ooxml/worksheet_writer.rb" => {
      "col_ref" => "column letters and a row number computed here, or the ref of a Hash cell, escaped where it is taken",
      "row_num_str" => "Integer#to_s",
      "row_ref" => "row_num_str, or nothing",
      "type" => "a literal, or the type of a Hash cell, escaped where it is taken",
      "attrs[:style_index]" => "written only if it is an Integer",
      "style_id" => "an Integer: resolve_style_id returns nothing else",
      "cell_style_id" => "an Integer: resolve_style_id returns nothing else",
      "row_style_id" => "written only if it is an Integer",
      "column_letter(col_index)" => "letters computed from an Integer",
      "style.attribute" => "built in CellStyle from a literal and a style_id",
      "style.number_start" => "built in CellStyle from a literal and a style_id",
      "style.text_start" => "built in CellStyle from a literal and a style_id",
      "empty_end" => "built in CellStyle from a literal and a style_id",
      "open" => "a parameter of the methods in TAG_APPENDERS, checked where they are called",
      "start" => "a parameter of the methods in TAG_APPENDERS, checked where they are called, or built in CellStyle",
      "val_str" => "Integer#to_s or Float#to_s",
      "sign" => "a literal",
      "whole" => "an Integer",
      "fraction" => "a constant from FRACTION_ENDS",
      "idx" => "an index of the shared strings, an Integer"
    },
    "lib/xlsxrb/ooxml/workbook_writer.rb" => {
      "count_str" => "Integer#to_s"
    }
  }.freeze

  # Rewrites the tags of a part that is read. The values are escaped in the part.
  PART_REWRITER = "lib/xlsxrb/ooxml/plain_markup.rb"

  ESCAPE_CALL = /\A(?:xml_escape|xml_escape_text|escape_xml|escape|XmlBuilder\.escape|Xlsxrb::Ooxml::XmlBuilder\.escape)\(.*\)\z/
  # Forms that cannot produce a character that needs escaping: an Integer, a constant,
  # a choice between two literals, and Base64.
  SAFE_ATTRIBUTE_VALUES = [
    /\.to_i\z/, /\AInteger\(.*\)\z/, /\.(?:size|length|count|bytesize)\z/, /\A\d+\z/,
    /\A[A-Z][A-Z0-9_]*\z/,
    /\?\s*(?:"[^"#]*"|\d+|:\w+)\s*:\s*(?:"[^"#]*"|\d+|:\w+)\z/,
    /\.pack\("m0"\)\z/
  ].freeze
  # An interpolation in an attribute value: ="...#{ , and a concatenation: ="' << value
  ATTRIBUTE_INTERPOLATION = /=\\?["'](?:[^"'#]|#(?!\{))*#\{/
  ATTRIBUTE_CONCATENATION = /="' *<< *([^<\n]+?) *(?=<<|$)/

  # The methods that append their arguments to the XML of a row as they are, with the positions of the
  # arguments that are parts of a tag.
  TAG_APPENDERS = { append_as_bytes: 0.., append_integer_cell: 1..3, append_float_cell: 1..3 }.freeze

  # Row and shared-string hot paths still build XML strings for throughput, so this reads
  # every file under lib/ and fails if any raw attribute construction appears outside
  # HOT_PATH_STRING_WRITERS, or if an attribute value in HOT_PATH_STRING_WRITERS is
  # neither escaped, nor of a safe form, nor listed in UNESCAPED_ATTRIBUTE_VALUES.
  #
  # Static inspection does not extend to element content (`>#{...}</`) in
  # string-interpolating writers because most element-content interpolations insert
  # pre-built child XML fragments that must not be escaped; a regex on source lines cannot
  # distinguish an unescaped text variable from a variable holding child XML elements
  # without maintaining an exhaustive list of fragment expressions.
  #
  # A cell of a row is appended with one call of String#append_as_bytes, whose arguments are
  # the parts of the tag. They are read from the syntax tree, and each one that is not a
  # literal follows the same rules as an attribute value.
  def test_writers_escape_every_attribute_value
    root = File.expand_path("..", __dir__)
    seen = 0
    unused = UNESCAPED_ATTRIBUTE_VALUES.to_h { |file, values| [file, values.keys] }
    offenses = []
    Dir[File.join(root, "lib/**/*.rb")].each do |path|
      file = path.delete_prefix("#{root}/")
      next if file == PART_REWRITER

      listed = UNESCAPED_ATTRIBUTE_VALUES.fetch(file, {})
      hot_path = HOT_PATH_STRING_WRITERS.include?(file)
      expressions = File.foreach(path, encoding: Encoding::UTF_8).with_index(1).flat_map { |line, number| attribute_values(line).map { |expression| [expression, number] } }
      expressions.concat(appended_parts(Prism.parse_file(path).value, hot_path))
      expressions.each do |expression, number|
        unless hot_path
          offenses << "#{file}:#{number}: raw attribute outside hot-path writers: #{expression}"
          next
        end

        seen += 1
        value = expression.delete_suffix(".to_s")
        next if value.match?(ESCAPE_CALL) || SAFE_ATTRIBUTE_VALUES.any? { |form| value.match?(form) }

        if listed.key?(value)
          unused[file].delete(value)
        else
          offenses << "#{file}:#{number}: #{expression}"
        end
      end
    end

    assert_operator seen, :>, 80, "the patterns no longer match the attributes the hot-path writers write"
    assert_empty offenses, "written into an attribute as given; build XML with XmlBuilder, or escape each hot-path value or list it in UNESCAPED_ATTRIBUTE_VALUES"
    assert_empty unused.reject { |_file, values| values.empty? }, "listed in UNESCAPED_ATTRIBUTE_VALUES but not found"
  end

  # The check above reads the parts that are appended, in the forms that the writers use.
  def test_parts_appended_to_a_tag_are_found
    parts = lambda do |code, hot_path = true|
      appended_parts(Prism.parse(code).value, hot_path).map(&:first)
    end

    assert_equal %w[ref value], parts.call(%q(buf.append_as_bytes('<c r="', ref, '"><v>', value, "</v></c>")))
    assert_equal ["name"], parts.call(%q{(buf << "x").append_as_bytes('<c s="', starts[id] ||= %(" s="#{name}"><v>))})
    assert_equal ["column"], parts.call("buf.append_as_bytes(OPENS[index] || %(<c r=\"\#{column}))")
    assert_equal %w[a b], parts.call("buf.append_as_bytes(given ? a : b)")
    assert_empty parts.call('out.append_as_bytes(data, "<c>")', false)
    assert_equal ["ref"], parts.call(%q(out.append_as_bytes('<c r="', ref)), false)
  end

  def test_xml_builder_writers_emit_no_raw_start_tags
    root = File.expand_path("..", __dir__)
    files = %w[lib/xlsxrb/ooxml/writer.rb lib/xlsxrb/ooxml/crypto/agile.rb] +
            Dir[File.join(root, "lib/xlsxrb/ooxml/writer/*.rb")].map { |p| p.delete_prefix("#{root}/") }
    offenses = []
    files.each do |file|
      File.foreach(File.join(root, file), encoding: Encoding::UTF_8).with_index(1) do |line, number|
        next if line.lstrip.start_with?("#")

        offenses << "#{file}:#{number}: #{line.strip}" if line.match?(RAW_XML_START_TAG)
      end
    end

    assert_empty offenses, "XML writers migrated to XmlBuilder must not construct raw XML start tags"
  end

  private

  # Writes one sheet with Xlsxrb.build and with the streaming writer; returns both files.
  def write_both_modes(&)
    built = StringIO.new
    Xlsxrb.write(built, Xlsxrb.build { |b| b.sheet("S", &) })
    streamed = StringIO.new
    Xlsxrb.write(streamed) { |w| w.sheet("S", &) }
    [built.string, streamed.string]
  end

  def entry_names(bytes)
    Xlsxrb::Ooxml::ZipReader.open(bytes, &:entry_names)
  end

  def read_part(bytes, name)
    Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.read_entry(name) }
  end

  # The expressions a line of source writes into attribute values.
  # Returns the expressions, with their lines, that the calls of TAG_APPENDERS put into a tag. Outside of the
  # hot-path writers these methods append bytes of any kind, and a call counts only if it writes an attribute.
  def appended_parts(root, hot_path)
    found = []
    nodes = [root]
    while (node = nodes.pop)
      nodes.concat(node.compact_child_nodes)
      next unless node.is_a?(Prism::CallNode) && (positions = TAG_APPENDERS[node.name])

      arguments = (node.arguments&.arguments || [])[positions] || []
      next if !hot_path && arguments.none? { |argument| argument.is_a?(Prism::StringNode) && argument.unescaped.end_with?('="') }

      found.concat(arguments.flat_map { |argument| values_of_part(argument) })
    end
    found.map { |value| [value.slice, value.location.start_line] }
  end

  # Returns what an argument can put into a tag besides the literals in it.
  def values_of_part(node)
    case node
    when Prism::StringNode then []
    when Prism::InterpolatedStringNode then node.parts.flat_map { |part| part.is_a?(Prism::EmbeddedStatementsNode) ? part.statements.body : [] }
    when Prism::OrNode then values_of_part(node.left) + values_of_part(node.right)
    when Prism::IndexOrWriteNode then values_of_part(node.value)
    when Prism::IfNode then [node.statements, node.subsequent.statements].flat_map { |branch| values_of_part(branch.body.last) }
    when Prism::CallNode then node.name == :[] && node.receiver.is_a?(Prism::ConstantReadNode) ? [] : [node]
    else [node]
    end
  end

  def attribute_values(line)
    values = line.scan(ATTRIBUTE_CONCATENATION).flatten
    position = 0
    while (match = line.match(ATTRIBUTE_INTERPOLATION, position))
      first = match.end(0)
      depth = 1
      last = first
      while last < line.size && depth.positive?
        depth += 1 if line[last] == "{"
        depth -= 1 if line[last] == "}"
        last += 1
      end
      values << line[first...(last - 1)].strip if depth.zero?
      position = last
    end
    values
  end
end
