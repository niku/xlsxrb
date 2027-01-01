# frozen_string_literal: true

require "test_helper"
require "rbconfig"
require "tmpdir"
require_relative "../support/excel_rules"

# Checks written workbooks against rules that Excel enforces beyond the ECMA-376 schemas
# (see test/support/excel_rules.rb).
class ExcelRulesTest < Test::Unit::TestCase
  GALLERY = File.expand_path("../../examples/visual", __dir__)

  # Runs every gallery example in a subprocess, through StreamWriter or through Xlsxrb.build,
  # and writes the workbooks to out_dir.
  GALLERY_RUNNER = <<~RUBY
    require "xlsxrb"
    gallery, out_dir, mode = ARGV.shift(3)
    if mode == "build"
      Xlsxrb.singleton_class.prepend(Module.new do
        define_method(:write) do |target = Xlsxrb::OMITTED_TARGET, workbook = nil, **opts, &blk|
          return super(target, workbook, **opts, &blk) unless blk && workbook.nil?

          super(target, Xlsxrb.build(&blk), **opts.except(:shared_strings))
        end
      end)
    end
    Dir[File.join(gallery, "*.rb")].sort.each do |example|
      ARGV.replace([File.join(out_dir, File.basename(example, ".rb") + ".xlsx")])
      load example, true
    end
  RUBY

  def assert_no_violations(data, label)
    violations = ExcelRules.check(data)
    assert_empty(violations.map(&:to_s), label)
  end

  def base_workbook
    Xlsxrb.write(Xlsxrb.build do |b|
      b.style(:bold, bold: true)
      b.sheet("Data") do |s|
        s.row(%w[Region Quarter Sales], cell_styles: %i[bold bold bold])
        s.row(["East", "Q1", 10])
        s.row(["West", "Q2", 20])
        s.table("A1:C3", name: "Sales", columns: %w[Region Quarter Sales])
        s.comment("A2", "note")
        s.pivot_table("Data!A1:C3", field_names: %w[Region Quarter Sales], row_fields: ["Region"], column_fields: ["Quarter"],
                                    data_fields: [{ field: "Sales" }], items: { 0 => %w[East West], 1 => %w[Q1 Q2] }, destination: "E1")
      end
    end)
  end

  # Returns base_workbook with the given parts replaced, or with a block applied to their XML.
  def patched(changes)
    parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(base_workbook)).read_all
    changes.each { |name, change| parts[name] = change.respond_to?(:call) ? change.call(parts.fetch(name)) : change }
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| parts.each { |name, xml| zip.add_entry(name, xml) } }
    io.string
  end

  def rules(data) = ExcelRules.check(data).map(&:rule).uniq

  test "the base workbook follows every rule" do
    assert_no_violations(base_workbook, "base workbook")
  end

  test "a row or column pivot field without items is reported" do
    data = patched("xl/pivotTables/pivotTable1.xml" => ->(xml) { xml.sub(%r{<pivotField axis="axisRow"([^>]*)>.*?</pivotField>}m, '<pivotField axis="axisRow"\1/>') })
    assert_equal([:pivot_axis_items], rules(data))
  end

  test "a default subtotal item on a field with defaultSubtotal=0 is reported" do
    data = patched("xl/pivotTables/pivotTable1.xml" => ->(xml) { xml.sub('<pivotField axis="axisRow" showAll="0"', '<pivotField axis="axisRow" showAll="0" defaultSubtotal="0"') })
    assert_equal([:pivot_default_subtotal], rules(data))
  end

  test "pivot items past the cache's shared items are reported" do
    data = patched("xl/pivotTables/pivotTable1.xml" => ->(xml) { xml.sub('<item x="1"/>', '<item x="5"/>') })
    assert_equal([:pivot_items], rules(data))
  end

  test "a table style that is neither built in nor defined is reported" do
    data = patched("xl/tables/table1.xml" => ->(xml) { xml.sub(/<tableStyleInfo name="[^"]*"/, '<tableStyleInfo name="{name: &quot;TableStyleMedium2&quot;}"') })
    assert_equal([:style_name], rules(data))
  end

  test "a style index past its list is reported" do
    data = patched("xl/worksheets/sheet1.xml" => ->(xml) { xml.sub(/<c r="A2"([^>]*)>/, '<c r="A2" s="99"\1>') })
    assert_equal([:style_index], rules(data))
  end

  test "a comment without a VML note is reported" do
    data = patched("xl/drawings/vmlDrawing1.vml" => ->(xml) { xml.sub(%r{<x:Row>1</x:Row>}, "<x:Row>7</x:Row>") })
    assert_equal([:comment_notes], rules(data))
  end

  test "a relationship to a missing part and a part without a content type are reported" do
    data = patched("xl/_rels/workbook.xml.rels" => ->(xml) { xml.sub("</Relationships>", '<Relationship Id="rId99" Type="x" Target="missing.xml"/></Relationships>') },
                   "xl/extra.bin" => "x")
    assert_equal(%i[relationship_target content_type], rules(data))
  end

  test "cell text and sheet names over Excel's limits in UTF-16 code units are reported" do
    emoji = [0x1F600].pack("U")
    within = patched("xl/workbook.xml" => ->(xml) { xml.sub('name="Data"', %(name="#{emoji * 15}")) })
    assert_equal([], rules(within).grep(:text_length))

    long_name = patched("xl/workbook.xml" => ->(xml) { xml.sub('name="Data"', %(name="#{emoji * 16}")) })
    assert_include(ExcelRules.check(long_name).map(&:to_s), "text_length xl/workbook.xml: a sheet name has 32 UTF-16 code units, over 31")

    io = StringIO.new
    Xlsxrb.write(io, shared_strings: false, strict_excel_mode: false) { |w| w.sheet("S") { |s| s.row([emoji * 16_384, "x" * 32_767]) } }
    assert_equal(["text_length xl/worksheets/sheet1.xml: an inline string has 32768 UTF-16 code units, over 32767"],
                 ExcelRules.check(io.string).select { |v| v.rule == :text_length }.map(&:to_s))
    io = StringIO.new
    Xlsxrb.write(io, strict_excel_mode: false) { |w| w.sheet("S") { |s| s.row(["x" * 32_768]) } }
    assert_equal(["text_length xl/sharedStrings.xml: shared string 0 has 32768 UTF-16 code units, over 32767"],
                 ExcelRules.check(io.string).select { |v| v.rule == :text_length }.map(&:to_s))
    # Escaped control characters count as the one character they stand for.
    io = StringIO.new
    Xlsxrb.write(io) { |w| w.sheet("S") { |s| s.row([("x" * 32_766) + 1.chr]) } }
    assert_equal([], ExcelRules.check(io.string).select { |v| v.rule == :text_length })
  end

  test "a part stored twice is reported" do
    parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(base_workbook)).read_all
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) do |zip|
      parts.each { |name, xml| zip.add_entry(name, xml) }
      zip.add_entry("xl/styles.xml", parts["xl/styles.xml"])
    end
    assert_equal([:duplicate_entry], rules(io.string))
  end

  test "gallery workbooks follow the rules when streamed, built, and loaded and written again" do
    Dir.mktmpdir do |dir|
      %w[stream build].each do |mode|
        out_dir = File.join(dir, mode)
        Dir.mkdir(out_dir)
        _, err, status = Open3.capture3(RbConfig.ruby, "-I", File.expand_path("../../lib", __dir__), "-e", GALLERY_RUNNER, GALLERY, out_dir, mode)
        assert_true(status.success?, "#{mode} gallery run failed: #{err.lines.first(5).join}")

        files = Dir[File.join(out_dir, "*.xlsx")]
        assert_equal(Dir[File.join(GALLERY, "*.rb")].size, files.size, "#{mode} gallery outputs")
        files.each do |file|
          data = File.binread(file)
          assert_no_violations(data, "#{mode} #{File.basename(file)}")
          loaded = Xlsxrb.load(StringIO.new(data))
          assert_no_violations(Xlsxrb.write(loaded), "#{mode} #{File.basename(file)} loaded and written")
          assert_no_violations(Xlsxrb.write(without_kept_parts(loaded)), "#{mode} #{File.basename(file)} loaded and written from the attributes")
        end
      end
    end
  end

  test "charts across multiple sheets are numbered sequentially without duplicate zip entries" do
    build_proc = lambda do |w|
      w.sheet("SheetA") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 10])
        s.chart(type: :column, title: "ChartA", from_column: 3, from_row: 0, to_column: 8, to_row: 10,
                series: [{ name: "S1", categories: "SheetA!$A$2:$A$2", values: "SheetA!$B$2:$B$2" }])
      end
      w.sheet("SheetB") do |s|
        s.row(%w[Cat Val])
        s.row(["B", 20])
        s.chart(type: :line, title: "ChartB", from_column: 3, from_row: 0, to_column: 8, to_row: 10,
                series: [{ name: "S2", categories: "SheetB!$A$2:$A$2", values: "SheetB!$B$2:$B$2" }])
      end
    end

    [
      ["stream", Xlsxrb.write(&build_proc)],
      ["build", Xlsxrb.write(Xlsxrb.build(&build_proc))]
    ].each do |mode, data|
      assert_no_violations(data, "#{mode} multi-sheet charts")
      entry_names = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).entry_names
      assert_include(entry_names, "xl/charts/chart1.xml", "#{mode}: missing chart1.xml")
      assert_include(entry_names, "xl/charts/chart2.xml", "#{mode}: missing chart2.xml")

      wb = Xlsxrb.load(StringIO.new(data))
      assert_equal("ChartA", wb.sheet(0).charts.first.title.text)
      assert_equal("ChartB", wb.sheet(1).charts.first.title.text)
    end
  end

  test "mixed image and chart on a single sheet preserve distinct content types and chart numbers" do
    minimal_png = [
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

    build_proc = lambda do |w|
      w.sheet("Mixed") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 10])
        s.image(minimal_png, extension: "png", from_column: 0, from_row: 3, to_column: 2, to_row: 6)
        s.chart(type: :column, title: "MixedChart", from_column: 3, from_row: 0, to_column: 8, to_row: 10,
                series: [{ name: "S1", categories: "Mixed!$A$2:$A$2", values: "Mixed!$B$2:$B$2" }])
      end
    end

    [
      ["stream", Xlsxrb.write(&build_proc)],
      ["build", Xlsxrb.write(Xlsxrb.build(&build_proc))]
    ].each do |mode, data|
      assert_no_violations(data, "#{mode} mixed image and chart")
      entry_names = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).entry_names
      assert_include(entry_names, "xl/media/image1.png", "#{mode}: missing image1.png")
      assert_include(entry_names, "xl/charts/chart1.xml", "#{mode}: missing chart1.xml")

      wb = Xlsxrb.load(StringIO.new(data))
      assert_equal(1, wb.sheet(0).images.size)
      assert_equal(1, wb.sheet(0).charts.size)
      assert_equal("MixedChart", wb.sheet(0).charts.first.title.text)
    end
  end

  test "duplicate sheet names (as Excel compares them), sheetIds, or out-of-bounds activeTab are reported" do
    dup_name = patched("xl/workbook.xml" => ->(xml) { xml.sub("</sheets>", '<sheet name="data" sheetId="2" r:id="rId1"/></sheets>') })
    assert_include(rules(dup_name), :workbook_sheet)

    width_dup_name = patched("xl/workbook.xml" => ->(xml) { xml.sub("</sheets>", "<sheet name=\"\uFF24ata\" sheetId=\"2\" r:id=\"rId1\"/></sheets>") })
    assert_include(rules(width_dup_name), :workbook_sheet)

    dup_id = patched("xl/workbook.xml" => ->(xml) { xml.sub("</sheets>", '<sheet name="Other" sheetId="1" r:id="rId1"/></sheets>') })
    assert_include(rules(dup_id), :workbook_sheet)

    bad_active = patched("xl/workbook.xml" => ->(xml) { xml.sub("<sheets>", '<bookViews><workbookView activeTab="3"/></bookViews><sheets>') })
    assert_include(rules(bad_active), :workbook_sheet)
  end

  test "out-of-range shared string indexes and mismatched uniqueCount are reported" do
    bad_idx = patched("xl/worksheets/sheet1.xml" => ->(xml) { xml.sub(%r{<c r="A1"([^>]*)><v>\d+</v></c>}, '<c r="A1"\1><v>999</v></c>') })
    assert_include(rules(bad_idx), :shared_string_reference)

    bad_unique = patched("xl/sharedStrings.xml" => ->(xml) { xml.sub(/uniqueCount="\d+"/, 'uniqueCount="999"') })
    assert_include(rules(bad_unique), :shared_string_reference)
  end

  test "invalid table column counts or duplicate column names are reported" do
    bad_cols = patched("xl/tables/table1.xml" => ->(xml) { xml.sub('name="Quarter"', 'name="Region"') })
    assert_include(rules(bad_cols), :table_integrity)

    width_cols = patched("xl/tables/table1.xml" => ->(xml) { xml.sub('name="Quarter"', "name=\"\uFF32egion\"") })
    assert_include(rules(width_cols), :table_integrity)

    bad_count = patched("xl/tables/table1.xml" => ->(xml) { xml.sub('<tableColumns count="3">', '<tableColumns count="5">') })
    assert_include(rules(bad_count), :table_integrity)
  end

  test "a table column formula that holds the short form of a row reference is reported" do
    with_formula = lambda do |tag, formula|
      column = "<tableColumn id=\"1\" name=\"Region\"><#{tag}>#{formula}</#{tag}></tableColumn>"
      rules(patched("xl/tables/table1.xml" => ->(xml) { xml.sub(%r{<tableColumn id="1" name="Region"[^>]*/>}) { column } }))
    end
    assert_equal([:table_integrity], with_formula.call("calculatedColumnFormula", "[@Quarter]&amp;1"))
    assert_equal([:table_integrity], with_formula.call("totalsRowFormula", "SUM(Sales[@Quarter])"))
    assert_equal([], with_formula.call("calculatedColumnFormula", "Sales[[#This Row],[Quarter]]&amp;\"[@x]\""))
  end

  test "a defined name that Excel treats as the same name as a table is reported" do
    colliding = patched("xl/workbook.xml" => ->(xml) { xml.sub("</sheets>", "</sheets><definedNames><definedName name=\"\uFF33ALES\">1</definedName></definedNames>") })
    assert_include(rules(colliding), :defined_name_integrity)
  end

  test "table names and defined names that Excel does not accept are reported" do
    table = ->(name) { rules(patched("xl/tables/table1.xml" => ->(xml) { xml.sub(' name="Sales"', " name=\"#{name}\"") })) }
    defined = lambda do |name|
      rules(patched("xl/workbook.xml" => ->(xml) { xml.sub("</sheets>", "</sheets><definedNames><definedName name=\"#{name}\">1</definedName></definedNames>") }))
    end
    ["", "1st", "a b", "a-b", "a:b", "?a", ".a", "true", "FALSE", "R", "c", "rC", "R2D2", "r1c1", "C1x", "RC1x", "R1048576x", "c16384x", "R1_", "R12?x", "R1C1.x", "n" * 256, "\u{1F600}" * 128].each do |name|
      assert_equal([:table_integrity], table.call(name), name)
      assert_equal([:defined_name_integrity], defined.call(name), name)
    end
    ["a.b", "a?", "\\x", "_", "\u58F2\u4E0A", "Rate", "Cost", "RCx", "R0C", "RC0x", "R1048577x", "C16385x", "R1.", "R12.x", "C1.x", "RC1.x", "n" * 255, "#{"\u{1F600}" * 127}n"].each do |name|
      assert_equal([], table.call(name), name)
      assert_equal([], defined.call(name), name)
    end
    # Excel opens a workbook whose defined name is an A1 cell reference, and not one whose table name is.
    %w[A1 R1 C16384 RC1].each do |name|
      assert_equal([:table_integrity], table.call(name), name)
      assert_equal([], defined.call(name), name)
    end
  end

  test "custom properties whose names differ only by letter case are reported" do
    properties = lambda do |second|
      Xlsxrb.write(Xlsxrb.build(strict_excel_mode: false) do |b|
        b.custom_property("Owner", "a")
        b.custom_property(second, "b")
        b.sheet("Data") { |s| s.row([1]) }
      end)
    end
    assert_equal(['custom_property_names docProps/custom.xml: names that Excel takes for one: "Owner", "OWNER"'], ExcelRules.check(properties.call("OWNER")).map(&:to_s))
    assert_equal([], ExcelRules.check(properties.call("Owners")))
  end

  test "overlapping merged cells are reported" do
    data = Xlsxrb.write(strict_excel_mode: false) do |w|
      w.sheet("S") do |s|
        s.merge("A1:B2")
        s.merge("B2:C3")
        s.row(%w[a b c])
      end
    end
    assert_include(rules(data), :merged_cell)
  end

  test "out-of-range comment authorId and missing threaded comment personId are reported" do
    bad_author = patched("xl/comments1.xml" => ->(xml) { xml.sub('authorId="0"', 'authorId="5"') })
    assert_include(rules(bad_author), :comment_author)

    tc_data = Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row(["hi"])
        s.threaded_comment("A1", "note", author: "Alice")
      end
    end
    parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(tc_data)).read_all
    parts["xl/persons/person.xml"] = parts["xl/persons/person.xml"].sub(/id="[^"]+"/, 'id="{00000000-0000-0000-0000-000000000000}"')
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| parts.each { |name, xml| zip.add_entry(name, xml) } }
    assert_include(rules(io.string), :threaded_comment_person)
  end

  test "a chart without an axis it uses, and a surface or contour chart without a series axis, are reported" do
    %i[surface surface3d].each do |type|
      definition = lambda do |w|
        w.sheet("S") do |s|
          s.row(["a", 1, 2])
          s.chart(type, series: [{ categories: "S!$A$1:$A$1", values: "S!$B$1:$B$1" }, { categories: "S!$A$1:$A$1", values: "S!$C$1:$C$1" }])
        end
      end
      built = Xlsxrb.write(Xlsxrb.build(&definition))
      [built, Xlsxrb.write(&definition), Xlsxrb.write(without_kept_parts(Xlsxrb.load(StringIO.new(built))))].each { |data| assert_no_violations(data, type.inspect) }

      parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(built)).read_all
      check = lambda do |pattern|
        changed = parts.merge("xl/charts/chart1.xml" => parts.fetch("xl/charts/chart1.xml").gsub(pattern, ""))
        assert_not_equal(parts, changed)
        io = StringIO.new
        Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| changed.each { |name, xml| zip.add_entry(name, xml) } }
        rules(io.string)
      end
      loaded = Xlsxrb.load(StringIO.new(built)).sheets.first.charts.first.to_h
      assert_equal([nil, nil], loaded[:series].map { |series| series[:secondary_axis] })
      # The axis, the axis and its use, an axis that every chart has, and the use alone.
      assert_equal([:chart_axes], check.call(%r{<c:serAx>.*</c:serAx>}))
      assert_equal([:chart_axes], check.call(%r{<c:serAx>.*</c:serAx>|<c:axId val="3"/>}))
      assert_equal([:chart_axes], check.call(%r{<c:valAx>.*</c:valAx>}))
      assert_equal([:chart_axes], check.call(%r{<c:axId val="1"/>(?=<c:axId val="2"/>)}))
    end
  end

  test "a surface or contour chart with band formats has a cache, also when no cell of its series is known" do
    unknown = ["(S!$A$1,S!$A$3)", "[1]S!$A$1:$A$3", "{1,2,3}", "Nope!$A$1:$A$3"]
    define = lambda do |type, values, **more|
      lambda do |w|
        w.sheet("S") do |s|
          s.row([1])
          s.chart(type, series: values.map { |reference| { values: reference } }, **more)
        end
      end
    end
    bands = { band_formats: [{ index: 0, fill: { color: "FF0000" } }] }
    empty = '<c:numCache><c:ptCount val="0"/></c:numCache>'
    chart = ->(data) { Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all.fetch("xl/charts/chart1.xml").dup.force_encoding(Encoding::UTF_8) }
    %i[surface surface3d].product(unknown).each do |type, reference|
      definition = define.call(type, [reference, reference], **bands)
      built = Xlsxrb.build(&definition)
      data = Xlsxrb.write(built)
      loaded = Xlsxrb.load(StringIO.new(data))
      assert_equal(built, loaded, reference)
      retitled = loaded.with(sheets: [loaded[0].with(charts: [loaded[0].charts[0].with(title: "T")])])
      [data, Xlsxrb.write(&definition), Xlsxrb.write(loaded), Xlsxrb.write(retitled)].each do |written|
        assert_no_violations(written, reference)
        assert_equal(2, chart.call(written).scan(empty).size, reference)
      end
    end
    # The cells of one series are enough, and a chart without band formats needs none.
    assert_not_include(chart.call(Xlsxrb.write(Xlsxrb.build(&define.call(:surface, ["S!$A$1", *unknown], **bands)))), empty)
    [{}, { band_formats: [] }].each { |more| assert_not_include(chart.call(Xlsxrb.write(Xlsxrb.build(&define.call(:surface, unknown, **more)))), "numCache") }
    assert_no_violations(Xlsxrb.write(Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(:surface, series: [{ name: "a" }], **bands) } }), "without values")
  end

  test "a loaded chart with band formats and no cache is reported, and gets an empty one when it is written" do
    parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(Xlsxrb.write(Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        s.chart(:surface, series: [{ categories: "S!$A$1", values: "S!$A$1" }, { values: "S!$B$1" }], band_formats: [{ index: 0 }])
      end
    end))).read_all
    name = "xl/charts/chart1.xml"
    root = ->(text) { text.dup.force_encoding(Encoding::UTF_8).sub(/\A<\?xml.*?\?>\s*/, "") }
    cache = %r{<c:numCache>.*?</c:numCache>}
    xml = root.call(parts.fetch(name))
    repacked = lambda do |changed|
      io = StringIO.new
      Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| parts.merge(name => changed).each { |entry, text| zip.add_entry(entry, text) } }
      io.string
    end
    written = ->(data) { Xlsxrb.write(Xlsxrb.load(StringIO.new(data))) }
    chart = ->(data) { root.call(Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all.fetch(name)) }

    bare = repacked.call(xml.gsub(cache, ""))
    assert_equal([:chart_band_formats], rules(bare))
    assert_no_violations(written.call(bare), "loaded")
    assert_equal(xml.gsub(cache, '<c:numCache><c:ptCount val="0"/></c:numCache>'), chart.call(written.call(bare)))
    assert_equal(Xlsxrb.load(StringIO.new(bare)), Xlsxrb.load(StringIO.new(written.call(bare))))
    # Another prefix, and an extension after the formula.
    other = xml.gsub(cache, '<c:extLst><c:ext uri="{x}"/></c:extLst>').gsub("<c:", "<q:").gsub("</c:", "</q:").sub("xmlns:c=", "xmlns:q=")
    assert_equal(other.gsub("<q:extLst><q:ext uri", '<q:numCache><q:ptCount val="0"/></q:numCache><q:extLst><q:ext uri'), chart.call(written.call(repacked.call(other))))
    # One series with numbers, numbers that are no reference, and no band formats are left as they are.
    literal = "<c:numLit><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numLit>"
    [xml.sub(cache, ""), xml.gsub(%r{<c:numRef>.*?</c:numRef>}, literal), xml.gsub(cache, "").sub(%r{<c:bandFmts>.*</c:bandFmts>}, "")].each do |kept|
      data = repacked.call(kept)
      assert_empty(rules(data))
      assert_equal(kept, chart.call(written.call(data)))
    end
  end

  test "inverted twoCellAnchor drawing coordinates are reported" do
    data = Xlsxrb.write do |w|
      w.sheet("Charts") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 10])
        s.chart(type: :column, from_column: 2, from_row: 0, to_column: 6, to_row: 10,
                series: [{ name: "S1", categories: "Charts!$A$2:$A$2", values: "Charts!$B$2:$B$2" }])
      end
    end
    parts = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(data)).read_all
    parts["xl/drawings/drawing1.xml"] = parts["xl/drawings/drawing1.xml"].sub(%r{<xdr:to><xdr:col>\d+</xdr:col>}, "<xdr:to><xdr:col>0</xdr:col>")
    io = StringIO.new
    Xlsxrb::Ooxml::ZipWriter.open(io) { |zip| parts.each { |name, xml| zip.add_entry(name, xml) } }
    assert_include(rules(io.string), :drawing_anchor)
  end
end
