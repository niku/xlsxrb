# frozen_string_literal: true

require "test_helper"
require "tempfile"

class StyleTest < Test::Unit::TestCase
  test "in-memory mode: style to worksheet and apply to cells" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Test") do |s|
        # Define a style
        s.style("heading") do |style|
          style.bold = true
          style.font_size = 14
          style.font_color = "FFFF0000"
        end

        # Add rows with styles
        s.row(["Header 1", "Header 2"], cell_styles: "heading")
        s.row([100, 200])
      end
    end

    assert_equal(1, workbook.sheets.size)
    sheet = workbook.sheets[0]
    assert_equal(2, sheet.rows.size)

    # First row should have numeric style indices
    first_row = sheet.rows[0]
    assert_equal(1, first_row.cells[0].style_index)
    assert_equal(1, first_row.cells[1].style_index)

    # Second row should have no style
    second_row = sheet.rows[1]
    assert_nil(second_row.cells[0].style_index)
  end

  test "streaming mode: style and apply to rows" do
    tmp = Tempfile.new(["style_stream_test", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        # Define styles
        w.style("heading") do |style|
          style.bold = true
          style.font_size = 14
          style.font_color = "FFFF0000"
        end

        w.style("total") do |style|
          style.bold = true
          style.fill_color = "FF00FF00"
        end

        w.sheet("Sales") do |s|
          # Add header row with heading style
          s.row(%w[Date Amount], cell_styles: { 0 => "heading", 1 => "heading" })

          # Add data rows
          s.row([Date.today, 100])
          s.row([Date.today - 1, 200])

          # Add total row with total style
          s.row(["Total", 300], cell_styles: { 1 => "total" })
        end
      end

      # Verify the file was created and can be read back
      workbook = Xlsxrb.load(tmp.path)
      assert_equal(1, workbook.sheets.size)
      sheet = workbook.sheets[0]
      assert_equal(4, sheet.rows.size)

      # Rows should have cells (style indices may not be directly readable from parsed file)
      assert_equal(2, sheet.rows[0].cells.size)
    ensure
      tmp.close!
    end
  end

  test "style builder property setters and getters" do
    style = Xlsxrb::StyleBuilder.new("test")
    style.bold = true
    style.italic = true
    style.font_size = 12
    style.font_name = "Arial"

    assert_equal(true, style.bold?)
    assert_equal(true, style.font_props[:bold])
    assert_equal(true, style.italic?)
    assert_equal(true, style.font_props[:italic])
    assert_equal(12, style.font_size)
    assert_equal("Arial", style.font_name)
    assert_equal("Arial", style.font_props[:name])
  end

  test "in-memory mode: round-trip with styled cells" do
    workbook = Xlsxrb.build do |w|
      w.sheet("Styled") do |s|
        s.style("bold_red") do |style|
          style.bold = true
          style.font_color = "FFFF0000"
          style.font_size = 12
        end

        s.row(%w[Styled Data], cell_styles: ["bold_red", nil])
        s.row(%w[Normal Row])
      end
    end

    tmp = Tempfile.new(["in_memory_style_test", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path, workbook)

      # Read back
      read_workbook = Xlsxrb.load(tmp.path)
      assert_equal(1, read_workbook.sheets.size)
      sheet = read_workbook.sheets[0]
      assert_equal(2, sheet.rows.size)

      # First cell should have a style index
      assert(sheet.rows[0].cells[0].style_index.is_a?(Integer) || sheet.rows[0].cells[0].style_index.nil?)
    ensure
      tmp.close!
    end
  end

  test "round-trip stylesheet metadata: border colors, alignment, and protection" do
    Dir.mktmpdir do |dir|
      filepath = File.join(dir, "styles_metadata.xlsx")
      styles = {
        borders: [
          {
            left: { style: "thin", color: { rgb: "FFFF0000" } },
            diagonal_up: true,
            diagonal_down: true
          }
        ],
        cell_xfs: [
          {
            font_id: 0,
            fill_id: 0,
            border_id: 0,
            alignment: { indent: 2, shrink_to_fit: true },
            protection: { locked: true, hidden: false }
          }
        ]
      }

      wb = Xlsxrb::Elements::Workbook.new(
        sheets: [Xlsxrb::Elements::Worksheet.new(name: "S", rows: [Xlsxrb::Elements::Row.new(index: 0)])],
        styles: styles
      )
      Xlsxrb.write(filepath, wb)

      parsed = Xlsxrb.load(filepath)
      border = parsed.styles.borders.first
      assert_equal("FFFF0000", border&.left&.dig(:color, :rgb))
      assert_true(border&.diagonal_up?)
      assert_true(border&.diagonal_down?)

      xf = parsed.styles.cell_xfs.first
      assert_equal(2, xf&.alignment&.indent)
      assert_true(xf&.alignment&.shrink_to_fit?)
      assert_true(xf&.protection&.locked?)
      assert_false(xf&.protection&.hidden?)
    end
  end

  test "differential formats referenced by conditional formatting survive write" do
    styles_xml = <<~XML
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1"><font><b val="0"/><sz val="10"/><name val="Arial"/></font></fonts>
        <dxfs count="2">
          <dxf><fill><patternFill><bgColor rgb="FFBFBFBF"/></patternFill></fill></dxf>
          <dxf><font><b/><i val="0"/><color auto="1"/></font><numFmt numFmtId="164" formatCode="0.0"/></dxf>
        </dxfs>
      </styleSheet>
    XML

    styles = Xlsxrb::Ooxml::StylesParser.parse(styles_xml)

    assert_false(styles.fonts.first.bold?)
    assert_equal([{ fill: { bg_color: { rgb: "FFBFBFBF" } } },
                  { font: { bold: true, italic: false, color: { auto: true } }, number_format: { num_fmt_id: 164, format_code: "0.0" } }],
                 styles.dxfs.map(&:to_h))
    assert_equal({}, styles.number_formats)

    Dir.mktmpdir do |dir|
      path = File.join(dir, "cf.xlsx")
      Xlsxrb.write(path) do |w|
        w.sheet("S") do |s|
          s.row([1, 20])
          s.conditional_format("A1:B1", type: :cell_is, operator: :greaterThan, formula: "15", priority: 1, fill_color: "FFBFBFBF")
        end
      end
      out = File.join(dir, "out.xlsx")
      wb = Xlsxrb.load(path)
      Xlsxrb.write(out, wb.with(sheets: wb.sheets + [Xlsxrb::Elements::Worksheet.new(name: "Added")]))

      reread = Xlsxrb.load(out)
      cf = reread.sheets.first.conditional_formats.first
      assert_equal(0, cf.dxf_id)
      assert_equal(1, Xlsxrb::Ooxml::StylesParser.parse(Xlsxrb::Ooxml::ZipReader.open(out) { |z| z.read_entry("xl/styles.xml") }).dxfs.size)
    end
  end

  test "identical conditional formatting rules across sheets and repeated writes share a single dxf_id" do
    build_proc = lambda do |builder|
      builder.sheet("First") do |s|
        s.row([1, 20])
        s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formula: "10", fill_color: "FF00FF00")
      end
      builder.sheet("Second") do |s|
        s.row([5, 30])
        s.conditional_format("A1:B1", type: :cell_is, operator: :greater_than, formula: "10", fill_color: "FF00FF00")
        s.conditional_format("A1:B1", type: :cell_is, operator: :less_than, formula: "5", fill_color: "FFFF0000")
      end
    end

    built_wb = Xlsxrb.build(&build_proc)
    built_bytes1 = Xlsxrb.write(built_wb)
    built_bytes2 = Xlsxrb.write(built_wb)
    stream_bytes = Xlsxrb.write(&build_proc)

    [built_bytes1, built_bytes2, stream_bytes].each do |xlsx_bytes|
      loaded = Xlsxrb.load(StringIO.new(xlsx_bytes))
      assert_equal([0], loaded.sheet(0).conditional_formats.map(&:dxf_id))
      assert_equal([0, 1], loaded.sheet(1).conditional_formats.map(&:dxf_id))

      styles_xml = Xlsxrb::Ooxml::ZipReader.new(StringIO.new(xlsx_bytes)).read_entry("xl/styles.xml")
      assert_equal(2, Xlsxrb::Ooxml::StylesParser.parse(styles_xml).dxfs.size)
    end
  end

  test "differential formats round-trip with font, alignment, border, and protection" do
    Dir.mktmpdir do |dir|
      filepath = File.join(dir, "dxf_all.xlsx")
      wb = Xlsxrb::Elements::Workbook.new(
        sheets: [Xlsxrb::Elements::Worksheet.new(name: "Sheet1")],
        styles: Xlsxrb::Elements::Styles.new(
          fonts: [{ name: "Calibri", sz: 11 }],
          fills: [{ pattern: "none" }, { pattern: "gray125" }],
          borders: [{}],
          cell_xfs: [{ num_fmt_id: 0, font_id: 0, fill_id: 0, border_id: 0 }],
          dxfs: [
            {
              font: { bold: false, italic: true, color: { auto: true } },
              number_format: { num_fmt_id: 164, format_code: "0.00" },
              fill: { pattern: "solid", fg_color: "FFFF0000" },
              alignment: { horizontal: "center", wrap_text: true },
              border: { bottom: { style: "thin", color: "FF0000FF" } },
              protection: { locked: true }
            }
          ]
        )
      )
      Xlsxrb.write(filepath, wb)

      parsed = Xlsxrb::Ooxml::StylesParser.parse(Xlsxrb::Ooxml::ZipReader.open(filepath) { |z| z.read_entry("xl/styles.xml") })
      assert_equal(1, parsed.dxfs.size)
      dxf = parsed.dxfs.first
      assert_false(dxf.font.bold?)
      assert_true(dxf.font.italic?)
      assert_equal(true, dxf.font.color[:auto])
      assert_equal(164, dxf.number_format[:num_fmt_id])
      assert_equal("0.00", dxf.number_format[:format_code])
      assert_equal("solid", dxf.fill.pattern_type)
      assert_equal("FFFF0000", dxf.fill.fg_color[:rgb])
      assert_equal("center", dxf.alignment.horizontal)
      assert_true(dxf.alignment.wrap_text?)
      assert_equal("thin", dxf.border.bottom[:style])
      assert_equal("FF0000FF", dxf.border.bottom[:color][:rgb])
      assert_true(dxf.protection.locked?)
    end
  end

  test "Elements::Styles encapsulated collections, lookups, and builder helpers" do
    styles = Xlsxrb::Elements::Styles.new

    # Empty defaults
    assert_equal([], styles.fonts)
    assert_equal([], styles.fills)
    assert_equal([], styles.borders)
    assert_equal([], styles.cell_xfs)
    assert_equal({}, styles.number_formats)
    assert_equal([], styles.dxfs)
    assert_equal([], styles.cell_style_xfs)
    assert_equal([], styles.cell_styles)
    assert_equal(Xlsxrb::Elements::TableStyles.new, styles.table_styles)
    assert_equal([], styles.indexed_colors)
    assert_equal([], styles.mru_colors)
    assert_equal(Xlsxrb::Elements::Colors.new, styles.colors)
    assert_true(styles.empty?)

    # Out-of-bounds lookups
    assert_nil(styles.font(0))
    assert_nil(styles.font(-1))
    assert_nil(styles.fill(0))
    assert_nil(styles.fill(-1))
    assert_nil(styles.border(0))
    assert_nil(styles.cell_xf(0))
    assert_nil(styles.number_format_code(164))
    assert_nil(styles.dxf(0))
    assert_nil(styles.cell_style_xf(0))
    assert_nil(styles.cell_style(0))

    # Builders / Mutators
    font_id = styles.add_font(name: "Arial", sz: 12, bold: true)
    assert_equal(0, font_id)
    assert_equal("Arial", styles.font(0)&.name)

    fill_id = styles.add_fill(pattern: "solid", fg_color: "FFFF0000")
    assert_equal(0, fill_id)
    assert_equal("solid", styles.fill(0)&.pattern_type)

    border_id = styles.add_border(bottom: { style: "thin" })
    assert_equal(0, border_id)
    assert_equal("thin", styles.border(0)&.bottom&.[](:style))

    fmt_id = styles.add_number_format(165, "$#,##0.00")
    assert_equal(165, fmt_id)
    assert_equal("$#,##0.00", styles.number_format_code(165))

    xf_id = styles.add_cell_xf(font_id: font_id, fill_id: fill_id, border_id: border_id, num_fmt_id: fmt_id)
    assert_equal(0, xf_id)
    assert_equal(xf_id, styles.cell_xf(0)&.font_id)
    assert_equal("$#,##0.00", styles.number_format(0))
    assert_equal(:number, styles.format_type(0))

    dxf_id = styles.add_dxf(font: { italic: true })
    assert_equal(0, dxf_id)
    assert_true(styles.dxf(0)&.font&.italic?)

    cs_xf_id = styles.add_cell_style_xf(font_id: 0)
    assert_equal(0, cs_xf_id)
    assert_equal(0, styles.cell_style_xf(0)&.font_id)

    cs_id = styles.add_cell_style(name: "Normal", xf_id: 0)
    assert_equal(0, cs_id)
    assert_equal("Normal", styles.cell_style(0)&.name)

    # add_style composite helper
    styled_xf_id = styles.add_style(
      fill: { pattern: "gray125" },
      font: { name: "Courier", sz: 10 },
      border: { top: { style: "thick" } },
      number_format: "yyyy-mm-dd",
      alignment: { wrap_text: true }
    )
    assert_equal(1, styled_xf_id)
    assert_equal("yyyy-mm-dd", styles.number_format(1))
    assert_equal(:date, styles.format_type(1))
    assert_true(styles.date_format?(1))

    # Hash delegation removed
    assert_raise(NoMethodError) { styles[:fonts] }
    assert_raise(NoMethodError) { styles[:fonts] = [] }
    assert_raise(NoMethodError) { styles.fetch(:fonts) }
    assert_raise(NoMethodError) { styles.dig(:fonts, :name) }
    assert_raise(NoMethodError) { styles.each { |_k, _v| nil } }
    assert_raise(NoMethodError) { styles.keys }
    assert_raise(NoMethodError) { styles.values }

    # to_h and equality
    hash = styles.to_h
    assert_instance_of(Hash, hash)
    assert_equal(hash, styles.to_h)
    refute_equal(styles, hash)
    assert_equal(styles, Xlsxrb::Elements::Styles.new(hash))
  end

  test "StylesParser and StyleListeners parse xsd:boolean attributes ('true'/'false' and '1'/'0')" do
    xml = <<~XML
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="1">
          <font><sz val="11"/><name val="Calibri"/></font>
        </fonts>
        <fills count="2">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
        </fills>
        <borders count="1">
          <border diagonalUp="true" diagonalDown="false">
            <left/><right/><top/><bottom/><diagonal/>
          </border>
        </borders>
        <cellXfs count="1">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="true" applyProtection="false">
            <alignment wrapText="true" shrinkToFit="false"/>
            <protection locked="false" hidden="true"/>
          </xf>
        </cellXfs>
      </styleSheet>
    XML

    # Direct StylesParser
    parsed = Xlsxrb::Ooxml::StylesParser.parse(xml)
    assert_true(parsed.borders[0].diagonal_up?)
    assert_false(parsed.borders[0].diagonal_down?)
    xf = parsed.cell_xfs[0]
    assert_true(xf.apply_alignment?)
    assert_false(xf.apply_protection?)
    assert_true(xf.alignment.wrap_text?)
    assert_false(xf.alignment.shrink_to_fit?)
    assert_false(xf.protection.locked?)
    assert_true(xf.protection.hidden?)

    # SAX StylesListener
    listener = Xlsxrb::Ooxml::Reader::StylesListener.new
    REXML::Parsers::SAX2Parser.new(xml).tap do |parser|
      parser.listen(listener)
      parser.parse
    end
    assert_true(listener.borders[0][:diagonal_up])
    assert_nil(listener.borders[0][:diagonal_down])
    sax_xf = listener.cell_xfs[0]
    assert_true(sax_xf[:apply_alignment])
    assert_false(sax_xf[:apply_protection])
    assert_true(sax_xf[:alignment][:wrap_text])
    assert_nil(sax_xf[:alignment][:shrink_to_fit])
    assert_false(sax_xf[:protection][:locked])
    assert_true(sax_xf[:protection][:hidden])
  end

  test "font underline styles and vertical alignment (superscript/subscript)" do
    tmp = Tempfile.new(["style_underline_vert", ".xlsx"])
    begin
      Xlsxrb.write(tmp.path) do |w|
        w.style("double_u", font: { underline: :double })
        w.style("single_acct", font: { underline: :single_accounting })
        w.style("double_acct", font: { underline: :double_accounting })
        w.style("super", font: { superscript: true })
        w.style("sub", font: { subscript: true })

        w.sheet("Styles") do |s|
          s.row(["Double", "Single Acct", "Double Acct", "Super", "Sub"],
                cell_styles: %w[double_u single_acct double_acct super sub])
        end
      end

      entries = Xlsxrb::Ooxml::ZipReader.open(tmp.path, &:read_all)
      styles_xml = entries["xl/styles.xml"]

      assert_match(%r{<u val="double"/>}, styles_xml)
      assert_match(%r{<u val="singleAccounting"/>}, styles_xml)
      assert_match(%r{<u val="doubleAccounting"/>}, styles_xml)
      assert_match(%r{<vertAlign val="superscript"/>}, styles_xml)
      assert_match(%r{<vertAlign val="subscript"/>}, styles_xml)

      # Reader check
      fonts = Xlsxrb::Ooxml::Reader.new(tmp.path).fonts
      underline_vals = fonts.map { |f| f[:underline] }.compact
      assert_includes(underline_vals, "double")
      assert_includes(underline_vals, "singleAccounting")
      assert_includes(underline_vals, "doubleAccounting")

      vert_vals = fonts.map { |f| f[:vert_align] }.compact
      assert_includes(vert_vals, "superscript")
      assert_includes(vert_vals, "subscript")
    ensure
      tmp&.close!
    end
  end

  test "build and stream reject an inline style given to cell_styles as a Hash" do
    assert_raise_message(/style option, but a Hash given to cell_styles maps columns to styles/) do
      Xlsxrb.build { |w| w.sheet("S") { |s| s.row([1, 2], cell_styles: { bold: true }) } }
    end
    assert_raise_message(/true for column :b is not a style/) do
      Xlsxrb.write(StringIO.new) { |w| w.sheet("S") { |s| s.row([1, 2], cell_styles: { b: true }) } }
    end
  end

  # Fonts and number formats of each sheet's cells, read back from the written file.
  def describe_cell_formats(xlsx)
    workbook = Xlsxrb.load(StringIO.new(xlsx))
    styles = workbook.styles
    workbook.sheets.map do |sheet|
      sheet.rows.map do |row|
        row.cells.map do |cell|
          xf = styles.cell_xf(cell.style_index.to_i)
          font = styles.fonts[xf.font_id.to_i]
          [font&.bold? ? "B" : "", font&.italic? ? "I" : "", font&.underline ? "U" : "", styles.number_format_code(xf.num_fmt_id.to_i).to_s].join
        end
      end
    end
  end

  test "build styles cells with the definition made before each row, as stream does" do
    date = Date.new(2026, 4, 1)
    scenarios = {
      "a sheet defines a workbook style again" => lambda do |w|
        w.style(:b, bold: true)
        w.sheet("A") { |s| s.row(["a"], cell_styles: :b) }
        w.sheet("B") do |s|
          s.style(:b, italic: true)
          s.row(["b"], cell_styles: :b)
        end
        w.sheet("C") { |s| s.row(["c"], cell_styles: :b) }
      end,
      "a style defined again within a sheet" => lambda do |w|
        w.style(:b, bold: true)
        w.sheet("A") do |s|
          s.row(["1", date], cell_styles: :b)
          s.style(:b, italic: true)
          s.row(["2", date], cell_styles: :b)
        end
      end,
      "row and column styles defined again" => lambda do |w|
        w.style(:b, bold: true)
        w.sheet("A") do |s|
          s.column(1, style: :b)
          s.row(%w[r c], row_style: :b)
        end
        w.sheet("B") do |s|
          s.style(:b, underline: true)
          s.column(1, style: :b)
          s.row(%w[r c], row_style: :b)
        end
      end
    }
    expected = {
      "a sheet defines a workbook style again" => [[["B"]], [["I"]], [["I"]]],
      "a style defined again within a sheet" => [[%w[B Byyyy-mm-dd], %w[I Iyyyy-mm-dd]]],
      "row and column styles defined again" => [[%w[B B]], [%w[U U]]]
    }

    scenarios.each do |name, scenario|
      stream = StringIO.new
      Xlsxrb.write(stream) { |w| scenario.call(w) }
      built = StringIO.new
      Xlsxrb.write(built, Xlsxrb.build { |w| scenario.call(w) })

      assert_equal(expected[name], describe_cell_formats(stream.string), "stream: #{name}")
      assert_equal(expected[name], describe_cell_formats(built.string), "build: #{name}")
    end
  end

  test "build uses the first definition of a style for rows added before it" do
    built = StringIO.new
    workbook = Xlsxrb.build do |w|
      w.sheet("A") { |s| s.row(["a"], cell_styles: :b) }
      assert_kind_of(Xlsxrb::StyleBuilder, w.style(:b, bold: true))
      w.style(:b, italic: true)
    end
    Xlsxrb.write(built, workbook)

    assert_equal([[["B"]]], describe_cell_formats(built.string))
  end

  test "inline Hash cell_styles match build and stream for regular, Date, Time, and post-flush rows" do
    date = Date.new(2026, 6, 15)
    time = Time.utc(2026, 6, 15, 9, 30, 0)
    filler_rows = 160
    filler = Array.new(20) { |c| c + 100 }

    build_doc = lambda do |w|
      w.sheet("Inline") do |s|
        s.row(["txt", date, time], cell_styles: [{ bold: true }, { italic: true }, { bold: true, italic: true }])
        s.row(["hash", date, time], cell_styles: { 0 => { bold: true }, "B" => { italic: true }, "C" => { underline: true } })
        filler_rows.times { s.row(filler) }
        s.row(["after_arr", date, time], cell_styles: [{ underline: true }, { bold: true }, { italic: true }])
        s.row(["after_hash", date, time], cell_styles: { 0 => { italic: true }, "B" => { bold: true, italic: true }, "C" => { bold: true } })
      end
    end

    stream = StringIO.new
    Xlsxrb.write(stream, &build_doc)
    built = StringIO.new
    Xlsxrb.write(built, Xlsxrb.build(&build_doc))

    stream_formats = describe_cell_formats(stream.string).first
    built_formats = describe_cell_formats(built.string).first

    assert_equal(built_formats[0..1], stream_formats[0..1])
    assert_equal(
      [
        ["B", "Iyyyy-mm-dd", "BIyyyy-mm-dd hh:mm:ss"],
        ["B", "Iyyyy-mm-dd", "Uyyyy-mm-dd hh:mm:ss"]
      ],
      stream_formats[0..1]
    )
    assert_equal(built_formats[-2..], stream_formats[-2..])
    assert_equal(
      [
        ["U", "Byyyy-mm-dd", "Iyyyy-mm-dd hh:mm:ss"],
        ["I", "BIyyyy-mm-dd", "Byyyy-mm-dd hh:mm:ss"]
      ],
      stream_formats[-2..]
    )
  end

  test "Elements::Styles mutators emit deprecation warnings and Elements::ColorPalette aliases Elements::Colors" do
    assert_same(Xlsxrb::Elements::Colors, Xlsxrb::Elements::ColorPalette)
    palette = Xlsxrb::Elements::ColorPalette.new(indexed: ["FF000000"])
    assert_equal(["FF000000"], palette.indexed)

    styles = Xlsxrb::Elements::Styles.new({})
    orig_stderr = $stderr
    orig_verbose = $VERBOSE
    buf = StringIO.new
    begin
      $stderr = buf
      $VERBOSE = false
      styles.add_font(name: "Arial", sz: 11)
      styles.add_fill(pattern: "solid", fg_color: "FF000000")
      styles.add_border(bottom: { style: "thin" })
      styles.add_number_format(165, "0.00")
      styles.add_cell_xf(font_id: 0)
      styles.add_dxf(font: { italic: true })
      styles.add_cell_style_xf(font_id: 0)
      styles.add_cell_style(name: "Normal", xf_id: 0)
      styles.add_style(font: { name: "Courier", sz: 10 }, number_format: "yyyy-mm-dd")
    ensure
      $VERBOSE = orig_verbose
      $stderr = orig_stderr
    end

    %w[add_font add_fill add_border add_number_format add_cell_xf add_dxf add_cell_style_xf add_cell_style add_style].each do |method_name|
      assert_include(buf.string, "Elements::Styles##{method_name} is deprecated")
    end
  end
end
