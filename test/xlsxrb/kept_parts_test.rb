# frozen_string_literal: true

require "test_helper"
require_relative "../support/excel_rules"

# What of a loaded workbook is written as it was read (ADR 0071).
class KeptPartsTest < Test::Unit::TestCase
  REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
  XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  PNG = ["89504E470D0A1A0A0000000D4948445200000001000000010802000000907753DE0000000C49444154" \
         "08D763F8CFC0000000020001E221BC330000000049454E44AE426082"].pack("H*").freeze
  ANCHOR = <<~XML.delete("\n")
    <xdr:from><xdr:col>%<column>d</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>%<last>d</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  XML
  BOX = '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
  STYLE = '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' \
          '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>'
  CHART_STYLE = '<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>'
  CHART_COLORS = '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" meth="cycle" id="10"/>'

  def anchor(content, column: 1)
    %(<xdr:twoCellAnchor>#{format(ANCHOR, column: column, last: column + 2)}#{content}<xdr:clientData/></xdr:twoCellAnchor>)
  end

  def shape(id, name, extra = STYLE, link: nil)
    %(<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="#{id}" name="#{name}">#{link}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr>#{BOX}#{extra}</xdr:sp>)
  end

  def connector(id, from, to)
    '<xdr:cxnSp macro=""><xdr:nvCxnSpPr>' \
      "<xdr:cNvPr id=\"#{id}\" name=\"Line #{id}\"/><xdr:cNvCxnSpPr><a:stCxn id=\"#{from}\" idx=\"3\"/><a:endCxn id=\"#{to}\" idx=\"1\"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>#{BOX.sub("rect", "line")}#{STYLE}</xdr:cxnSp>"
  end

  def picture(id, rid)
    %(<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="#{id}" name="P#{id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="#{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>#{BOX}</xdr:pic>)
  end

  def group(id, *members)
    %(<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="#{id}" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>#{members.join}</xdr:grpSp>)
  end

  def frame(id, rid)
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>' \
      "<xdr:cNvPr id=\"#{id}\" name=\"Frame\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>" \
      "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"#{rid}\"/></a:graphicData></a:graphic></xdr:graphicFrame>"
  end

  def drawing(*anchors, declarations: "")
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"#{REL}\" xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"#{declarations}>#{anchors.join}</xdr:wsDr>"
  end

  def relationships(*entries)
    %(<Relationships xmlns="#{PACKAGE_REL}">#{entries.map { |id, type, target, mode| %(<Relationship Id="#{id}" Type="#{type.include?(":") ? type : "#{REL}/#{type}"}" Target="#{target}"#{%( TargetMode="#{mode}") if mode}/>) }.join}</Relationships>)
  end

  def chart_part(title: "<c:strRef><c:f>Data!$A$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>k</c:v></c:pt></c:strCache></c:strRef>", extra: "")
    <<~XML.delete("\n")
      <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="#{REL}">
      <c:chart><c:title><c:tx>#{title}</c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>
      <c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>
      <c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.00</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
      <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
      <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
      </c:plotArea><c:plotVisOnly val="1"/></c:chart>#{extra}</c:chartSpace>
    XML
  end

  # Returns the bytes of a workbook with a sheet Data, whose drawing has the parts given.
  def file(parts)
    bytes = Xlsxrb.write(Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        s.row(%w[k v])
        s.row(["a", 1])
        s.row(["b", 2])
        s.shape(preset: :rect, from_column: 4, from_row: 1, to_column: 5, to_row: 3)
      end
      b.sheet("Other") { |s| s.row(["x"]) }
    end)
    rewrite(bytes, parts)
  end

  def read(bytes)
    Xlsxrb.load(StringIO.new(bytes))
  end

  def rewrite(bytes, parts)
    entries = Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.entry_names.to_h { |name| [name, zip.read_entry(name)] } }
    types = parts.keys.grep(%r{\Axl/(charts|media)/[^_/]*\z}).map do |name|
      type = name.end_with?(".xml") ? "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" : "image/png"
      %(<Override PartName="/#{name}" ContentType="#{type}"/>)
    end
    entries["[Content_Types].xml"] = entries["[Content_Types].xml"].sub("</Types>", "#{types.join}</Types>")
    out = StringIO.new
    out.binmode
    Xlsxrb::Ooxml::ZipWriter.open(out) { |zip| entries.merge(parts).each { |name, data| zip.add_binary_entry(name, data) } }
    out.string
  end

  def with_drawing(*anchors, rels: [], parts: {}, declarations: "")
    file({ "xl/drawings/drawing1.xml" => drawing(*anchors, declarations: declarations),
           "xl/drawings/_rels/drawing1.xml.rels" => relationships(*rels), **parts })
  end

  # A picture with a border line, a source rectangle, and an opacity, which `with` puts aside while it checks the changes.
  def framed_picture(id, rid)
    picture(id, rid)
      .sub("<a:blip r:embed=\"#{rid}\"/>", "<a:blip r:embed=\"#{rid}\"><a:alphaModFix amt=\"50000\"/></a:blip><a:srcRect l=\"10000\"/>")
      .sub("</a:prstGeom>", "</a:prstGeom><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln>")
  end

  def parts_of(bytes)
    assert_empty ExcelRules.check(bytes)
    Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.entry_names.to_h { |name| [name, zip.read_entry(name)] } }
  end

  def drawing_of(workbook)
    parts_of(Xlsxrb.write(workbook))["xl/drawings/drawing1.xml"]
  end

  def with_sheet(workbook, index = 0, **changes)
    workbook.with(sheets: workbook.sheets.each_with_index.map { |sheet, i| i == index ? sheet.with(**changes) : sheet })
  end

  # A copy without what was kept.
  def plain(workbook)
    Xlsxrb::Elements::Workbook.new(sheets: workbook.sheets, styles: workbook.styles)
  end

  def chart_file(chart = chart_part, rels: [], parts: {})
    with_drawing(anchor(frame(2, "rId7")), rels: [["rId7", "chart", "../charts/chart9.xml"]],
                                           parts: { "xl/charts/chart9.xml" => chart, "xl/charts/_rels/chart9.xml.rels" => relationships(*rels), **parts })
  end

  test "the drawings and the charts of files that another library wrote are the same in the file that is written" do
    fixtures = Dir[File.expand_path("../fixtures/reader_generated/*.xlsx", __dir__)]
    omit "the fixtures are not generated" if fixtures.empty?
    body = ->(xml) { xml.sub(/\A\s*<\?xml.*?\?>\s*/m, "").force_encoding(Encoding::UTF_8) }
    charts = fixtures.sum do |path|
      loaded = Xlsxrb.load(path)
      next 0 unless loaded.sheets.any? { |sheet| sheet.charts.any? || sheet.shapes.any? || sheet.images.any? }

      before, after = [File.binread(path), Xlsxrb.write(loaded)].map do |bytes|
        Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.entry_names.sort.grep(%r{charts?/chart[^/]*\.xml\z}).map { |name| body.call(zip.read_entry(name)) } }
      end
      # Excel does not open the file whose chart has band formats and no cache, so the chart gets an empty one.
      before = before.map { |xml| xml.sub(%r{(?<=</c:f>)(?=</c:numRef>)}, '<c:numCache><c:ptCount val="0"/></c:numCache>') } if File.basename(path).include?("band_fmts")
      assert_equal before, after, path
      read(Xlsxrb.write(loaded)).sheets.zip(loaded.sheets) do |written, sheet|
        assert_equal [sheet.charts, sheet.shapes, sheet.images.map(&:data)], [written.charts, written.shapes, written.images.map(&:data)], path
      end
      before.size
    end
    assert_operator charts, :>, 50
  end

  test "the anchors of a drawing are written as they were read, in their order" do
    anchors = [anchor(shape(3, "One")), anchor(connector(9, 3, 5)), anchor(picture(4, "rId3")), anchor(shape(5, "Two", STYLE), column: 6),
               anchor(group(6, shape(7, "In"), picture(8, "rId3")))]
    workbook = read(with_drawing(*anchors, rels: [["rId3", "image", "../media/image1.png"]], parts: { "xl/media/image1.png" => PNG }))
    parts = parts_of(Xlsxrb.write(workbook))
    written = parts["xl/drawings/drawing1.xml"].gsub(/ xmlns:c="[^"]*"/, "").gsub(/"rId\d"/, '"rId3"')
    assert_equal drawing(*anchors).gsub(/ xmlns:c="[^"]*"/, "").sub(/\A.*?<xdr:wsDr/m, "<xdr:wsDr"), written.sub(/\A.*?<xdr:wsDr/m, "<xdr:wsDr")
    assert_equal ["xl/media/image1.png"], parts.keys.grep(/media/)
    assert_equal workbook, read(Xlsxrb.write(workbook))
  end

  test "a change of one object leaves the others, the lines, and the order" do
    bytes = with_drawing(anchor(shape(3, "One")), anchor(connector(9, 3, 5)), anchor(shape(5, "Two")))
    workbook = read(bytes)
    first, second = workbook[0].shapes
    written = drawing_of(with_sheet(workbook, shapes: [first.with(name: "New", discard_unsupported: true), second]))
    assert_equal ["New", "Line 9", "Two"], written.scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten
    assert_equal 2, written.scan("<xdr:style>").size
    assert_include written, '<a:stCxn id="3" idx="3"/><a:endCxn id="5" idx="1"/>'

    # New objects are behind the others, in their order.
    more = (1..20).map { |number| Xlsxrb::Elements::Shape.new(name: "New #{number}", preset: :rect, from_column: 0, from_row: 0, to_column: 1, to_row: 1) }
    assert_equal ["One", "Line 9", "Two", *more.map(&:name)], drawing_of(with_sheet(workbook, shapes: [first, second, *more])).scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten

    # Equal attributes are no change.
    assert_equal 3, drawing_of(with_sheet(workbook, shapes: [first.with(name: "One"), second])).scan("<xdr:style>").size
  end

  test "the objects of a kind are written in the order that the sheet has them in" do
    bytes = with_drawing(anchor(shape(3, "One")), anchor(picture(4, "rId3")), anchor(connector(9, 3, 5)), anchor(shape(5, "Two")), anchor(shape(6, "Three")),
                         rels: [["rId3", "image", "../media/image1.png"]], parts: { "xl/media/image1.png" => PNG })
    workbook = read(bytes)
    names = ->(book) { drawing_of(book).scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten }
    one, two, three = workbook[0].shapes
    held = names.call(workbook)
    assert_equal ["One", "Line 9", "Two", "Three"], held - [held[1]]
    { [three, two, one] => %w[Three Two One], [two, one, three] => %w[Two One Three], [three, one] => %w[Three One] }.each do |shapes, order|
      changed = with_sheet(workbook, shapes: shapes)
      # The places are those of the objects that are written, so the picture and the line stay between them.
      assert_equal order, names.call(changed) - [held[1], "Line 9"]
      assert_equal changed, read(Xlsxrb.write(changed))
      # They are written as they were read, and so is the line.
      assert_equal shapes.size + 1, drawing_of(changed).scan("<xdr:style>").size
    end
    assert_equal ["Three", held[1], "Line 9", "Two", "One"], names.call(with_sheet(workbook, shapes: [three, two, one]))

    # An object that is changed, or in another place, keeps its turn.
    renamed = with_sheet(workbook, shapes: [three.with(name: "New", discard_unsupported: true), two.with(from_row: 20, to_row: 22), one])
    assert_equal ["New", held[1], "Line 9", "Two", "One"], names.call(renamed)
    assert_equal renamed, read(Xlsxrb.write(renamed))
  end

  test "the pictures and the charts of a loaded sheet are written in another order" do
    workbook = read(Xlsxrb.write do |w|
      w.sheet("S") do |s|
        s.row([1, 2])
        2.times { |index| s.image("#{PNG}#{index}", from_column: index) }
        %w[S!$A$1 S!$B$1].each { |cell| s.chart(:bar, title: cell, series: [{ values: cell }]) }
      end
    end)
    %i[images charts].each do |kind|
      changed = with_sheet(workbook, kind => workbook[0].public_send(kind).reverse)
      assert_equal changed, read(Xlsxrb.write(changed)), kind.inspect
    end
  end

  test "a picture with a line, a source rectangle, and an opacity is unchanged by the attributes that it has" do
    workbook = read(with_drawing(anchor(framed_picture(4, "rId3")), rels: [["rId3", "image", "../media/image1.png"]], parts: { "xl/media/image1.png" => PNG }))
    image = workbook[0].images.first
    assert_not_nil image.line
    assert_equal [10.0, 50.0], [image.source_rect.left, image.alpha_modulation]

    assert_same image, image.with(name: image.name)
    assert_include drawing_of(with_sheet(workbook, images: [image.with(line: image.line)])), '<a:prstDash val="dash"/>'
    changed = image.with(name: "New", discard_unsupported: true)
    assert_equal [image.line, image.source_rect, 50.0], [changed.line, changed.source_rect, changed.alpha_modulation]
    assert_not_include drawing_of(with_sheet(workbook, images: [changed])), "prstDash"
  end

  test "a line is no longer connected with an object that is removed, and stays without any object" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(connector(9, 3, 5)), anchor(shape(5, "Two"))))
    written = drawing_of(with_sheet(workbook, shapes: workbook[0].shapes.last(1)))
    assert_not_include written, "stCxn"
    assert_include written, '<a:endCxn id="5" idx="1"/>'

    # A new object does not take the number of the removed one.
    new_shape = Xlsxrb::Elements::Shape.new(id: 3, name: "New", preset: :rect, from_column: 0, from_row: 0, to_column: 1, to_row: 1)
    assert_not_include drawing_of(with_sheet(workbook, shapes: [workbook[0].shapes.last, new_shape])), "stCxn"

    alone = drawing_of(with_sheet(workbook, shapes: []))
    assert_equal ["Line 9"], alone.scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten
  end

  test "a group is written as it was read while its members are, and its members are written without it otherwise" do
    workbook = read(with_drawing(anchor(group(6, shape(7, "A"), shape(8, "B")))))
    assert_include drawing_of(workbook), "<xdr:grpSp>"
    one, two = workbook[0].shapes
    [[one.with(name: "C", discard_unsupported: true), two], [one]].each do |shapes|
      written = drawing_of(with_sheet(workbook, shapes: shapes))
      assert_not_include written, "grpSp"
      assert_equal shapes.map(&:name), written.scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten
    end
  end

  test "a line that was connected with a group is not connected with a member of it" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(connector(9, 6, 3)), anchor(group(6, shape(7, "A"), shape(8, "B")))))
    assert_include drawing_of(workbook), '<a:stCxn id="6" idx="3"/>'
    one, first, second = workbook[0].shapes
    written = drawing_of(with_sheet(workbook, shapes: [one, first.with(name: "C", discard_unsupported: true), second]))
    assert_not_include written, "stCxn"
    assert_equal %w[3 9 7 8], written.scan(/<xdr:cNvPr id="(\d+)"/).flatten
  end

  test "a chart that something else in the drawing names, and one that is said to be outside the file, are written from the attributes" do
    rels = [["rId7", "chart", "../charts/chart9.xml"]]
    named = anchor(shape(3, "One", STYLE, link: '<a:hlinkClick r:id="rId7"/>'))
    [[named, anchor(frame(2, "rId7"))], [anchor(frame(2, "rId7")), named]].each do |anchors|
      written = drawing_of(read(with_drawing(*anchors, rels: rels, parts: { "xl/charts/chart9.xml" => chart_part })))
      assert_not_include written, "<xdr:style>"
      assert_equal 1, written.scan("<xdr:twoCellAnchor xmlns:c=").size
    end
    outside = drawing_of(read(with_drawing(anchor(frame(2, "rId7")), rels: [[*rels[0], "External"]], parts: { "xl/charts/chart9.xml" => chart_part })))
    assert_not_include outside, "<xdr:twoCellAnchor xmlns:c="
  end

  test "an object that is there twice gets two numbers, and one can move to another sheet" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(shape(5, "Two"))))
    first = workbook[0].shapes.first
    written = drawing_of(with_sheet(workbook, shapes: [first, first]))
    assert_equal %w[3 2], written.scan(/<xdr:cNvPr id="(\d+)"/).flatten
    assert_equal 2, written.scan("<xdr:style>").size

    moved = with_sheet(with_sheet(workbook, shapes: []), 1, shapes: [first])
    assert_include drawing_of(moved), "<xdr:style>"
  end

  test "an object given to another workbook, or a workbook made of the sheets, is written from the attributes" do
    workbook = read(with_drawing(anchor(shape(3, "One"))))
    other = read(with_drawing(anchor(shape(4, "Two"))))
    assert_equal 1, drawing_of(with_sheet(other, shapes: other[0].shapes + workbook[0].shapes)).scan("<xdr:style>").size
    assert_not_include drawing_of(plain(workbook)), "<xdr:style>"
  end

  test "a kept object with a relationship that is not listed, or that is missing, is written from its attributes" do
    link = '<a:hlinkClick r:id="rId3"/>'
    bytes = ->(*rel) { with_drawing(anchor(shape(3, "One", STYLE, link: link)), rels: rel) }
    kept = parts_of(Xlsxrb.write(read(bytes.call(["rId3", "hyperlink", "https://example.com/?a=1&amp;b=2", "External"]))))
    assert_include kept["xl/drawings/drawing1.xml"], '<a:hlinkClick r:id="rId1"/>'
    assert_include kept["xl/drawings/_rels/drawing1.xml.rels"], 'Target="https://example.com/?a=1&amp;b=2" TargetMode="External"'
    place = parts_of(Xlsxrb.write(read(bytes.call(["rId3", "hyperlink", "#Other!A1"]))))
    assert_match(%r{Target="#Other!A1"/>}, place["xl/drawings/_rels/drawing1.xml.rels"])

    [["rId3", "hyperlink", "../../secret.xml"], ["rId3", "chart", "../charts/chart1.xml"], ["rId3", Xlsxrb::Ooxml::KeptParts::CHART_STYLE, "../media/p.xml"], ["rId3", Xlsxrb::Ooxml::KeptParts::CHART_COLORS, "../media/p.xml"],
     ["rId3", "", "../media/p.png"], ["rId3", "oleObject", "../media/p.png"], ["rId3", "image", "../media/none.png"], ["rId4", "image", "../media/p.png"],
     ["rId3", "image", "../media/p.bin"]].each do |rel|
      parts = parts_of(Xlsxrb.write(read(rewrite(bytes.call(rel), { "xl/media/p.bin" => "x", "xl/media/p.xml" => CHART_STYLE }))))
      assert_not_include parts["xl/drawings/drawing1.xml"], "<xdr:style>", rel.inspect
      assert_not_include parts.keys, "xl/drawings/_rels/drawing1.xml.rels"
    end
  end

  test "a chart is written as it was read, with its style and its colors under the names of the writer" do
    rels = [["rId1", Xlsxrb::Ooxml::KeptParts::CHART_STYLE, "style5.xml"], ["rId2", Xlsxrb::Ooxml::KeptParts::CHART_COLORS, "colors5.xml"]]
    bytes = chart_file(rels: rels, parts: { "xl/charts/style5.xml" => CHART_STYLE, "xl/charts/colors5.xml" => CHART_COLORS })
    workbook = read(bytes)
    parts = parts_of(Xlsxrb.write(workbook))
    body = ->(xml) { xml.sub(/\A<\?xml.*?\?>\s*/, "") }
    assert_equal body.call(chart_part), body.call(parts["xl/charts/chart1.xml"])
    assert_equal [CHART_STYLE, CHART_COLORS], [parts["xl/charts/style1.xml"], parts["xl/charts/colors1.xml"]].map(&body)
    assert_include parts["[Content_Types].xml"], 'PartName="/xl/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"'
    assert_include parts["[Content_Types].xml"], 'PartName="/xl/charts/colors1.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"'
    assert_include parts["xl/charts/_rels/chart1.xml.rels"], 'Target="style1.xml"'

    twice = parts_of(Xlsxrb.write(with_sheet(workbook, charts: workbook[0].charts * 2)))
    assert_equal %w[xl/charts/chart1.xml xl/charts/chart2.xml xl/charts/colors1.xml xl/charts/colors2.xml xl/charts/style1.xml xl/charts/style2.xml], twice.keys.grep(%r{xl/charts/[^_]}).sort
  end

  test "of two relationships of a drawing with one id, the one that was read is written" do
    rels = [["rId7", "image", "../media/image1.png"], ["rId7", "chart", "../charts/chart9.xml"]]
    workbook = read(with_drawing(anchor(frame(2, "rId7")), rels: rels, parts: { "xl/media/image1.png" => PNG, "xl/charts/chart9.xml" => chart_part }))
    parts = parts_of(Xlsxrb.write(workbook))
    assert_equal ["../charts/chart1.xml"], parts["xl/drawings/_rels/drawing1.xml.rels"].scan(/Target="([^"]*)"/).flatten
    assert_include parts["xl/charts/chart1.xml"], "<c:f>Data!$A$1</c:f>"
  end

  test "an anchor in which the default namespace changes is written as it was read" do
    extension = '<a:extLst><a:ext uri="{A}" xmlns="urn:one"><one/><two xmlns="urn:two"/></a:ext></a:extLst>'
    written = drawing_of(read(with_drawing(anchor(shape(3, "One", STYLE, link: extension)))))
    assert_include written, extension
  end

  test "a loaded shape that is given another number is written with it" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(shape(4, "Two"))))
    one, two = workbook[0].shapes
    assert_equal %w[50 4], drawing_of(with_sheet(workbook, shapes: [one.with(id: 50, discard_unsupported: true), two])).scan(/<xdr:cNvPr id="(\d+)"/).flatten
  end

  test "the frame and the content of a chart are changed apart" do
    workbook = read(chart_file)
    chart = workbook[0].charts.first
    moved = parts_of(Xlsxrb.write(with_sheet(workbook, charts: [chart.with(from_column: 7, to_column: 12)])))
    assert_include moved["xl/charts/chart1.xml"], "<c:f>Data!$A$1</c:f>"
    assert_include moved["xl/drawings/drawing1.xml"], "<xdr:col>7</xdr:col>"

    titled = parts_of(Xlsxrb.write(with_sheet(workbook, charts: [chart.with(title: "New")])))
    assert_include titled["xl/charts/chart1.xml"], "New"
    assert_not_include titled["xl/charts/chart1.xml"], "<c:f>Data!$A$1</c:f>"
    assert_include titled["xl/drawings/drawing1.xml"], '<c:chart r:id="rId1"/>'
    # Each key of the frame is one that a chart has, so that a new name of it is not taken for content.
    assert_empty Xlsxrb::Ooxml::KeptParts::CHART_FRAME_KEYS - Xlsxrb::Elements::Chart.instance_methods(false).map { |name| name.to_s.delete_suffix("?").to_sym }
  end

  test "the pictures of a kept chart and of a kept drawing are written once, and those outside the file stay links" do
    chart = chart_part(extra: '<c:spPr><a:blipFill><a:blip r:embed="rId4"/><a:stretch/></a:blipFill></c:spPr><c:extLst><c:ext uri="{B}"><a:blip r:link="rId5"/></c:ext></c:extLst>')
    outside = ["rId5", "image", "https://example.com/a.png", "External"]
    linked = group(7, shape(8, "In"), picture(10, "rId4"), picture(12, "rId5").sub("r:embed", "r:link"))
    bytes = with_drawing(anchor(linked), anchor(frame(2, "rId7")),
                         rels: [["rId7", "chart", "../charts/chart9.xml"], ["rId4", "image", "../media/image1.gif"], outside],
                         parts: { "xl/media/image1.gif" => PNG, "xl/charts/chart9.xml" => chart,
                                  "xl/charts/_rels/chart9.xml.rels" => relationships(["rId4", "image", "../media/image1.gif"], outside) })
    parts = parts_of(Xlsxrb.write(read(bytes)))
    assert_equal ["xl/media/image1.gif"], parts.keys.grep(/media/)
    assert_include parts["[Content_Types].xml"], '<Default Extension="gif" ContentType="image/gif"/>'
    %w[charts/_rels/chart1.xml.rels drawings/_rels/drawing1.xml.rels].each do |name|
      assert_include parts["xl/#{name}"], 'Target="../media/image1.gif"'
      assert_include parts["xl/#{name}"], 'Target="https://example.com/a.png" TargetMode="External"'
    end
    assert_include parts["xl/charts/chart1.xml"], '<a:blip r:embed="rId4"/>'
  end

  test "a chart part with a relationship that is not listed is written from the attributes" do
    { "chartUserShapes" => "../drawings/drawing5.xml", "package" => "../embeddings/book.xlsx", "themeOverride" => "../theme/themeOverride1.xml" }.each do |type, target|
      parts = parts_of(Xlsxrb.write(read(chart_file(rels: [["rId1", type, target]], parts: { target.delete_prefix("../").prepend("xl/") => "<x/>" }))))
      assert_not_include parts["xl/charts/chart1.xml"], "<c:f>Data!$A$1</c:f>"
      assert_equal 1, parts.keys.grep(%r{xl/(charts|embeddings|theme)/}).size
    end
    dangling = chart_part(extra: '<c:userShapes r:id="rId8"/>')
    assert_not_include parts_of(Xlsxrb.write(read(chart_file(dangling))))["xl/charts/chart1.xml"], "userShapes"
  end

  test "the values in a kept chart follow the cells" do
    workbook = read(chart_file)
    rows = workbook[0].rows
    changed = rows.map { |row| row.with(cells: row.cells.map { |cell| cell.ref == "B2" ? cell.with(value: 42) : cell }) }
    chart = parts_of(Xlsxrb.write(with_sheet(workbook, rows: changed)))["xl/charts/chart1.xml"]
    assert_include chart, '<c:formatCode>0.00</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>42</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>'
    assert_include chart, "<c:f>Data!$A$1</c:f>"

    # Another sheet does not concern the chart, and the name of a renamed one stays in it, as in a formula.
    untouched = parts_of(Xlsxrb.write(with_sheet(workbook, 1, rows: [])))["xl/charts/chart1.xml"]
    assert_equal parts_of(Xlsxrb.write(workbook))["xl/charts/chart1.xml"], untouched
    assert_equal untouched, parts_of(Xlsxrb.write(with_sheet(workbook, name: "Renamed")))["xl/charts/chart1.xml"]
  end

  def pivot_workbook
    Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        s.row(%w[Region Amount])
        s.row(["North", 1])
        s.row(["South", 2])
      end
      b.sheet("Pivot") do |s|
        s.pivot_table("Data!A1:B3", row_fields: [0], data_fields: [{ field: 1, name: "Sum" }], destination: "A3")
      end
    end
  end

  # Two pivot tables that share a cache, with content that the class does not hold.
  def pivot_file(cache: ->(xml) { xml }, table: ->(xml) { xml })
    bytes = Xlsxrb.write(pivot_workbook)
    parts = Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.entry_names.to_h { |name| [name, zip.read_entry(name)] } }
    first = parts.fetch("xl/pivotTables/pivotTable1.xml").sub("</pivotTableDefinition>", '<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"/></extLst></pivotTableDefinition>')
    definition = parts.fetch("xl/pivotCache/pivotCacheDefinition1.xml").sub(' refreshOnLoad="1"', "")
    rewrite(bytes, {
              "xl/pivotTables/pivotTable1.xml" => table.call(first), "xl/pivotCache/pivotCacheDefinition1.xml" => cache.call(definition),
              "xl/pivotTables/pivotTable2.xml" => first.sub(/ name="[^"]*"/, ' name="Second"').sub('ref="A3', 'ref="F3'),
              "xl/pivotTables/_rels/pivotTable2.xml.rels" => parts.fetch("xl/pivotTables/_rels/pivotTable1.xml.rels"),
              "xl/worksheets/_rels/sheet2.xml.rels" => relationships(["rId1", "pivotTable", "../pivotTables/pivotTable1.xml"], ["rId2", "pivotTable", "../pivotTables/pivotTable2.xml"])
            })
  end

  test "pivot tables are written as they were read and share their cache" do
    workbook = read(pivot_file)
    parts = parts_of(Xlsxrb.write(workbook))
    assert_equal %w[xl/pivotCache/pivotCacheDefinition1.xml], parts.keys.grep(/CacheDefinition\d+\.xml\z/)
    assert_equal 1, parts["xl/workbook.xml"].scan("<pivotCache ").size
    tables = ->(files) { files.values_at("xl/pivotTables/pivotTable1.xml", "xl/pivotTables/pivotTable2.xml").map { |xml| [xml.include?("962EF5D1"), xml[/cacheId="\d+"/]] } }
    assert_equal [[true, 'cacheId="1"']] * 2, tables.call(parts)
    assert_not_include parts["xl/pivotCache/pivotCacheDefinition1.xml"], "refreshOnLoad"

    first, second = workbook[1].pivot_tables
    changed = parts_of(Xlsxrb.write(with_sheet(workbook, 1, pivot_tables: [first.with(name: "New"), second])))
    assert_equal [false, true], tables.call(changed).map(&:first)
    assert_equal 2, changed["xl/workbook.xml"].scan("<pivotCache ").size
    assert_include changed["xl/pivotTables/pivotTable2.xml"], 'cacheId="2"'

    assert_include changed["xl/pivotTables/pivotTable1.xml"], 'name="New"'
    assert_equal [true, true], tables.call(parts_of(Xlsxrb.write(with_sheet(workbook, 1, pivot_tables: [first.with(name: first.name), second])))).map(&:first)

    # When the cells of the source have changed, Excel reads them again.
    assert_not_include parts_of(Xlsxrb.write(with_sheet(workbook, 1, rows: [])))["xl/pivotCache/pivotCacheDefinition1.xml"], "refreshOnLoad"
    rows = workbook[0].rows.first(2)
    assert_include parts_of(Xlsxrb.write(with_sheet(workbook, rows: rows)))["xl/pivotCache/pivotCacheDefinition1.xml"], 'refreshOnLoad="1"'
  end

  test "a chart of a pivot table is written as it was read while the pivot table is in the workbook" do
    built = pivot_workbook
    chart = Xlsxrb.build { |b| b.sheet("S") { |s| s.chart(:column, series: [{ values: "Data!$B$2:$B$3" }]) } }[0].charts
    bytes = Xlsxrb.write(with_sheet(built, 1, name: "It's R&D", charts: chart, pivot_tables: [built[1].pivot_tables.first.with(name: "Sales")]))
    part = Xlsxrb::Ooxml::ZipReader.open(bytes) { |zip| zip.read_entry("xl/charts/chart1.xml") }
    source = "<c:pivotSource><c:name>[Book.xlsx]'It''s R&amp;D'!Sales</c:name><c:fmtId val=\"0\"/></c:pivotSource>"
    workbook = read(rewrite(bytes, { "xl/charts/chart1.xml" => part.sub("<c:chart>", "#{source}<c:chart>").sub("</c:chartSpace>", '<c:extLst><c:ext uri="{A}"/></c:extLst></c:chartSpace>') }))
    written = ->(changed) { parts_of(Xlsxrb.write(changed)).fetch("xl/charts/chart1.xml") }
    assert_include written.call(workbook), source
    assert_include written.call(workbook), 'uri="{A}"'
    # The source names the pivot table by its name and its sheet.
    pivot_table = workbook[1].pivot_tables.first
    [{ pivot_tables: [] }, { name: "Other" }, { pivot_tables: [pivot_table.with(name: "Other")] }].each do |changes|
      assert_not_include written.call(with_sheet(workbook, 1, **changes)), 'uri="{A}"', changes.inspect
    end
  end

  test "a pivot table with a source outside the workbook is written from the attributes" do
    { 'type="worksheet"' => 'type="external" connectionId="1"', "<worksheetSource " => '<worksheetSource r:id="rId9" ' }.each do |from, to|
      bytes = pivot_file(cache: lambda { |xml|
        assert_include xml, from
        xml.sub(from, to)
      })
      parts = parts_of(Xlsxrb.write(read(bytes)))
      assert_not_include parts["xl/pivotCache/pivotCacheDefinition1.xml"], to
      assert_not_include parts["xl/pivotTables/pivotTable1.xml"], "962EF5D1"
    end
  end

  test "the parts beside a chart and those of a pivot table are kept only if they are XML that names no other part" do
    style = Xlsxrb::Ooxml::KeptParts::CHART_STYLE
    colors = Xlsxrb::Ooxml::KeptParts::CHART_COLORS
    kept = lambda do |*rels, chart: chart_part, parts: {}|
      files = { "xl/charts/style1.xml" => CHART_STYLE, "xl/charts/colors1.xml" => CHART_COLORS }
      parts_of(Xlsxrb.write(read(chart_file(chart, rels: rels, parts: { **files, **parts }))))["xl/charts/chart1.xml"].include?("<c:f>Data!$A$1</c:f>")
    end
    both = [["rId1", style, "style1.xml"], ["rId2", colors, "colors1.xml"]]
    assert_true kept.call(*both)
    [[both[0], ["rId1", colors, "colors1.xml"]], [both[0], ["rId2", style, "style1.xml"]], [["rId1", colors, "colors1.xml"], both[1]], [["rId1", style, "none.xml"]],
     [["rId1", style, "style1.xml", "External"]], [["rId1", colors, "colors1.xml", "External"]], [["rId1", "chart", "chart9.xml"]]].each do |rels|
      assert_false kept.call(*rels), rels.inspect
    end
    [CHART_STYLE.sub("/>", "><b></cs:chartStyle>"), CHART_STYLE.sub("/>", %( xmlns:r="#{REL}" r:id="rId1"/>)), "<!DOCTYPE a>#{CHART_STYLE}"].each do |xml|
      assert_false kept.call(*both, parts: { "xl/charts/style1.xml" => xml }), xml
    end
    assert_false kept.call(*both, parts: { "xl/charts/_rels/style1.xml.rels" => relationships(["rId1", "image", "../media/image1.png"]) })
    assert_false kept.call(*both, chart: chart_part(extra: '<c:userShapes r:id="rId1"/>'))
    assert_false kept.call(*both, chart: "#{chart_part}<!-- end -->")
  end

  RECORDS = '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" own="1"><r><s v="North"/><n v="1"/></r><r><s v="South"/><n v="2"/></r></pivotCacheRecords>'

  # A pivot table whose cache has records, with other text of a part or other relationships of the cache.
  def pivot_parts(records: RECORDS, rels: [["rId4", "pivotCacheRecords", "pivotCacheRecords1.xml"]], id: "rId4", extra: {}, **edits)
    cache = ->(xml) { (edits[:cache] || :itself.to_proc).call(xml.gsub(/ r:id="[^"]*"/, "").sub("<pivotCacheDefinition ", %(<pivotCacheDefinition own="1" #{%(r:id="#{id}" ) if id}))) }
    bytes = rewrite(pivot_file(cache: cache, table: edits[:table] || :itself.to_proc), { "xl/pivotCache/pivotCacheRecords1.xml" => records, "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels" => relationships(*rels), **extra })
    parts_of(Xlsxrb.write(read(bytes)))
  end

  test "the records of a pivot table are written as they were read, and a part that names another one is not" do
    parts = pivot_parts
    assert_equal RECORDS, parts["xl/pivotCache/pivotCacheRecords1.xml"].sub(/\A<\?xml.*?\?>\s*/, "")
    assert_include parts["xl/pivotCache/pivotCacheDefinition1.xml"], 'own="1"'
    assert_match(/Id="rId4"[^>]*Target="pivotCacheRecords1.xml"/, parts["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"])
    without = pivot_parts(id: nil, rels: [])
    assert_include without["xl/pivotCache/pivotCacheDefinition1.xml"], 'own="1"'
    assert_not_include without.keys, "xl/pivotCache/pivotCacheRecords1.xml"

    record = ["rId4", "pivotCacheRecords", "pivotCacheRecords1.xml"]
    naming = ->(xml, name) { xml.sub("<#{name} ", %(<#{name} xmlns:q="#{REL}" q:id="rId9" )) }
    end_comment = ->(xml) { "#{xml}<!-- end -->" }
    { "no relationship" => { rels: [] }, "another relationship" => { rels: [["rId5", *record.drop(1)]] }, "two relationships" => { rels: [record, ["rId5", *record.drop(1)]] },
      "a relationship that is not named" => { id: nil }, "outside" => { rels: [[*record, "External"]] }, "another kind" => { rels: [["rId4", "image", "pivotCacheRecords1.xml"]] },
      "two relationships that are named" => { rels: [["rId5", *record.drop(1)], record], cache: ->(xml) { xml.sub(' own="1"', %( own="1" xmlns:q="#{REL}" q:id="rId5")) } },
      "another source" => { cache: ->(xml) { xml.sub('type="worksheet"', 'type="external"') } }, "missing records" => { rels: [["rId4", "pivotCacheRecords", "none.xml"]] }, "records that name a part" => { records: naming.call(RECORDS, "pivotCacheRecords") },
      "records with a comment" => { records: end_comment.call(RECORDS) }, "a cache with a comment" => { cache: end_comment }, "a source with a connection" => { cache: ->(xml) { xml.sub('type="worksheet"', 'type="worksheet" connectionId="1"') } },
      "no source" => { cache: ->(xml) { xml.sub(%r{<cacheSource.*</cacheSource>}m, "") } } }.each do |name, options|
      assert_not_include pivot_parts(**options)["xl/pivotCache/pivotCacheDefinition1.xml"], 'own="1"', name
    end
    assert_include pivot_parts(cache: ->(xml) { xml.sub('type="worksheet"', 'type="worksheet" connectionId="0"') })["xl/pivotCache/pivotCacheDefinition1.xml"], 'own="1"'

    second = relationships(["rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml"], ["rId2", "image", "../media/p.png"])
    [{ table: ->(xml) { naming.call(xml, "pivotTableDefinition") } }, { table: end_comment }, { table: ->(xml) { xml.sub(/ cacheId="\d+"/, "") } }, { extra: { "xl/pivotTables/_rels/pivotTable1.xml.rels" => second } }].each do |options|
      assert_not_include pivot_parts(**options)["xl/pivotTables/pivotTable1.xml"], "962EF5D1", options.inspect
    end
  end

  test "the values that a part of a chart holds are replaced where the cells have others" do
    part = lambda do |kind, points, prefix = "c:", format = nil|
      held = points.map { |index, value| %(<#{prefix}pt idx="#{index}"><#{prefix}v>#{value}</#{prefix}v></#{prefix}pt>) }.join
      %(<#{prefix}f>'A &amp; B'!$A$1:$A$3</#{prefix}f> <#{prefix}#{kind}Cache>#{format}<#{prefix}ptCount val="3"/>#{held}</#{prefix}#{kind}Cache>)
    end
    write = lambda do |xml, values|
      references = []
      written = Xlsxrb::Ooxml::KeptParts::ChartPart.new("<a>#{xml}</a>", []).with_values do |reference|
        references << reference
        values && [3, values]
      end
      assert_equal ["'A & B'!$A$1:$A$3"], references
      written[%r{\A<a>(.*)</a>\z}, 1]
    end
    numbers = part.call("num", [[0, "1.50"], [2, "-2E1"]], "c:", "<c:formatCode>0.0</c:formatCode>")
    # The same values stay in the form they had, and so does a reference to a sheet that is not changed.
    assert_equal numbers, write.call(numbers, [[0, 1.5], [1, "text"], [2, -20]])
    assert_equal numbers, write.call(numbers, nil)
    assert_equal part.call("num", [[0, "1.5"], [1, "7"]], "c:", "<c:formatCode>0.0</c:formatCode>"), write.call(numbers, [[0, 1.5], [1, 7], [2, nil]])
    assert_equal part.call("num", [[0, "1.7"], [2, "-20"]], "c:", "<c:formatCode>0.0</c:formatCode>"), write.call(numbers, [[0, 1.7], [2, -20]])
    assert_equal part.call("num", [[1, "1.5"], [2, "-20"]], "c:", "<c:formatCode>0.0</c:formatCode>"), write.call(numbers, [[1, 1.5], [2, -20]])

    texts = part.call("str", [[0, "R &#38; D"], [1, "2.0"]], "")
    assert_equal texts, write.call(texts, [[0, "R & D"], [1, "2.0"], [2, nil]])
    assert_equal part.call("str", [[0, "R &amp; D"], [1, "2"]], ""), write.call(texts, [[0, "R & D"], [1, 2]])

    # Excel fills the labels of several levels when the part has none.
    levels = part.call("multiLvlStr", [[0, "a"]])
    assert_equal "<c:f>'A &amp; B'!$A$1:$A$3</c:f>", write.call(levels, [[0, "a"]])
  end

  test "the numbers of a part are written into the first element, over the ones that it has" do
    xml = %(<?p?><a b="1" é="日" cc='22'><b b="1"/></a>)
    assert_equal %(<?p?><a dd="4" b="100" é="日" cc='3'><b b="1"/></a>), Xlsxrb::Ooxml::KeptParts.with_root_attributes(xml, { "b" => 100, "dd" => 4, "cc" => 3 })
  end

  test "the name of the pivot table of a chart is read whatever the prefix of the names is" do
    { '<c:pivotSource><c:name>[B]S!P &amp; "Q"</c:name>' => '[B]S!P & "Q"', '<pivotSource xmlns="urn:c"> <name>N</name>' => "N", "<ch.1:pivotSource x='1' y='2'><ch.1:name>N</ch.1:name>" => "N",
      "<c:pivotSource><c:name></c:name>" => "", "<c:pivotSource/>" => "", "<c:chart/>" => nil }.each do |xml, name|
      assert_equal name, Xlsxrb::Ooxml::KeptParts.pivot_source_name("<c:chartSpace>#{xml}")
    end
  end

  test "a pivot table of another file is written from its attributes, and one that names no format does not need the styles" do
    workbook = read(pivot_file)
    kept = ->(changed) { parts_of(Xlsxrb.write(changed)).slice("xl/pivotTables/pivotTable1.xml", "xl/pivotTables/pivotTable2.xml").values.map { |xml| xml.include?("962EF5D1") } }
    own, other = [workbook, read(pivot_file)].map { |book| book[1].pivot_tables }
    assert_equal [false, true], kept.call(with_sheet(workbook, 1, pivot_tables: [other[0], own[1]]))
    built = Xlsxrb::Elements::PivotTable.new(**own[0].to_h)
    assert_equal [true, false], kept.call(with_sheet(workbook, 1, pivot_tables: [own[0], built.with(name: "Built")]))

    bold = Xlsxrb::Elements::DifferentialFormat.new(font: { bold: true })
    more = workbook.styles.with(differential_formats: [bold], number_formats: { 170 => "0.000", 172 => "0.0" })
    assert_equal [true, true], kept.call(workbook.with(styles: more))
    styles = Xlsxrb::Ooxml::ZipReader.open(Xlsxrb.write(workbook.with(styles: more))) { |zip| zip.read_entry("xl/styles.xml") }
    { 'numFmtId="14"' => true, 'own="170"' => true, 'numFmtId="163"' => false, 'numFmtId="170"' => false, 'numFmtId="1000"' => false, 'dataDxfId="0"' => true }.each do |attribute, expected|
      styled = pivot_file(table: ->(xml) { xml.sub("<dataField ", "<dataField #{attribute} ") })
      loaded = read(rewrite(styled, { "xl/styles.xml" => styles }))
      assert_equal more.number_formats, loaded.styles.number_formats
      assert_equal [true, true], kept.call(loaded), attribute
      assert_equal expected, kept.call(loaded.with(styles: loaded.styles.with(number_formats: { 170 => "0", 172 => "0.0" })))[0], attribute
      # So does the format of a field of the cache.
      dated = read(rewrite(pivot_file(cache: ->(xml) { xml.sub(/(<cacheField [^>]*)numFmtId="\d+"/) { "#{Regexp.last_match(1)}#{attribute}" } }), { "xl/styles.xml" => styles }))
      assert_equal expected, kept.call(dated.with(styles: dated.styles.with(number_formats: { 170 => "0", 172 => "0.0" })))[0], attribute
      # The numbers stand for the same formats when others are added.
      added = loaded.styles.with(differential_formats: [bold, bold], number_formats: { 171 => "0", 172 => "0.0", 170 => "0.000" })
      assert_equal [true, true], kept.call(loaded.with(styles: added)), attribute
    end
  end

  test "a kept pivot table with a differential format is written from its attributes with other styles" do
    formats = '<formats count="1"><format dxfId="0"><pivotArea/></format></formats>'
    workbook = read(pivot_file(table: ->(xml) { xml.sub("<extLst>", "#{formats}<extLst>") }))
    assert_include parts_of(Xlsxrb.write(workbook))["xl/pivotTables/pivotTable1.xml"], formats
    dxfs = [Xlsxrb::Elements::DifferentialFormat.new(font: { bold: true })]
    first = read(rewrite(Xlsxrb.write(workbook.with(styles: workbook.styles.with(differential_formats: dxfs))), {}))
    assert_equal dxfs, first.styles.differential_formats
    assert_not_include parts_of(Xlsxrb.write(first.with(styles: first.styles.with(differential_formats: []))))["xl/pivotTables/pivotTable1.xml"], formats
  end

  test "what is kept is in no comparison, no Hash, and no text, and can be shared between Ractors" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(connector(9, 3, 3)), anchor(frame(4, "rId1")),
                                 rels: [["rId1", "chart", "../charts/chart1.xml"]], parts: { "xl/charts/chart1.xml" => chart_part }))
    copy = plain(workbook)
    assert_equal workbook[0], copy[0]
    objects = [workbook[0].shapes.first, workbook[0].charts.first, workbook[0]]
    objects.each do |object|
      bare = object.class.new(**(object.is_a?(Xlsxrb::Elements::Worksheet) ? object.to_h.except(:selection) : object.to_h))
      assert_equal bare, object
      assert_equal bare.hash, object.hash
      assert_equal bare.to_h, object.to_h
      assert_equal bare.inspect, object.inspect
      assert_equal bare.deconstruct_keys(nil), object.deconstruct_keys(nil)
    end
    assert_true Ractor.shareable?(workbook)
    assert_true Ractor.shareable?(read(pivot_file))
  end

  # The text of each anchor of a drawing with the content given, or nil for one that is not kept.
  def anchors_of(*contents, declarations: "")
    parts = Xlsxrb::Ooxml::KeptParts::DrawingMarkup.parts(%(<xdr:wsDr xmlns:xdr="#{XDR}" xmlns:r="#{REL}"#{declarations}>#{contents.join}</xdr:wsDr>))
    parts&.map do |pieces, ids|
      next unless pieces

      Xlsxrb::Ooxml::KeptParts::Anchor.new(pieces, [], 1).to_xml(numbers: { 3 => 13, 8 => 18 }, written: { 5 => true }, relationship_ids: ids.to_h { |id| [id, "new#{id}"] })
    end
  end

  test "a part is kept as it is only if it can stand in another file" do
    ["<a/>", "<a>1</a>\n", %(<a b="" c = 'd="' e="f&amp;">"g"</a>), "<!-- <b> -->\n<?p <c> ?>\n<a/>", "<é:a><b/><![CDATA[</b>]]></é:a>"].each { |xml| assert_equal xml, Xlsxrb::Ooxml::KeptParts.body(xml) }
    ["<?xml version = '1.0' encoding = 'utf-8' ?>\n", '<?xml version="1.0"?>', '<?xml version="1.0" encoding="UTF-16"?>'].each { |declaration| assert_equal "<a/>", Xlsxrb::Ooxml::KeptParts.body("#{declaration}<a/>") }
    strict = '<a xmlns="http://purl.oclc.org/ooxml/drawingml/main"/>'
    assert_equal '<a xmlns="http://schemas.openxmlformats.org/drawingml/2006/main"/>', Xlsxrb::Ooxml::KeptParts.body(strict)
    ["<a>\xFF</a>", '<?xml version="1.1"?><a/>', '<?xml encoding="UTF-8"?><a/>', '<?xml version="1.0" encoding="Shift_JIS"?><a/>', "<!DOCTYPE a><a/>", "<a><!DOCTYPE b><b/></a>",
     "", "x<a/>", "<a/>x", "<a/><a/>", "<a></a><a></a>", "<a></a><b/>", "<a></a><!-- -->", '<a xmlns:b="urn:a&#47;b"/>', "<a><b xmlns = 'urn:a&amp;b'/></a>", '<a b="1"c="2"/>', "<a><b c='1'd:e = '2'/></a>", strict.sub("/>", ' xmlns:b="http://purl.oclc.org/ooxml/other"/>')].each do |xml|
      assert_nil Xlsxrb::Ooxml::KeptParts.body(xml), xml
    end
  end

  test "a part with a character or a reference that XML does not have is not kept" do
    kept = "<a>&amp;&lt;&gt;&quot;&apos;&#9;&#10;&#13;&#032;&#40;&#128512;&#x9;&#xA;&#xd;&#x0020;&#x1F600;\t\r\n</a>"
    assert_equal kept, Xlsxrb::Ooxml::KeptParts.body(kept)
    ["R & D", "&nbsp;", "&", "&amp", "&#;", "&#1;", "&#031;", "&#x;", "&#x1F;", "&#x0b;", "\u0001", "\v", "\u001F", "\uFFFE"].each { |text| assert_nil Xlsxrb::Ooxml::KeptParts.body("<a>#{text}</a>"), text }

    title = "<c:rich><a:bodyPr/><a:p><a:r><a:t>R & D</a:t></a:r></a:p></c:rich>"
    assert_include parts_of(Xlsxrb.write(read(chart_file(chart_part(title: title)))))["xl/charts/chart1.xml"], "<a:t>R &amp; D</a:t>"
  end

  test "the tags of a part are found between comments, instructions, and character data" do
    tags = lambda do |xml|
      found = []
      size = Xlsxrb::Ooxml::KeptParts::Markup.each_tag(xml.b.freeze) { |tag| found << [tag.kind, tag.prefix, tag.name, *tag.attributes.map { |name, value, first| [name, value, xml.b.byteslice(first, value.bytesize) == value.b] }] }
      [size, *found]
    end
    text = %(<!--><a>--><?p <b> ?><x:c d="é>" 名 = '"'><![CDATA[<e>]]>&lt;<f/></x:c>)
    assert_equal [text.bytesize, [:open, "x", "c", ["d", "é>", true], ["名", '"', true]], [:empty, "", "f"], [:close, "x", "c"]], tags.call(text)
    ["<a><!-- <b/>", "<a><![CDATA[ <b/>", "<a><?p <b/>", '<a b="<"/>', "<a", "< a/>", '<a b="1"c="2"/>', "<a b/>", '<a b="1"/ >'].each { |xml| assert_nil tags.call(xml).first, xml }
  end

  test "what an anchor declares, and the attributes of other namespaces in it, are kept" do
    own = '<x:a><x:cNvPr xmlns:p="urn:p" id="3" p:id="{A}" xml:lang="ja"><p:creationId id="{B}"/></x:cNvPr></x:a>'
    other = '<x:a xmlns:p="urn:other"><p:creationId p:id="1"/></x:a>'
    declared = %( xmlns:x="urn:x")
    first, second = anchors_of(own, other, declarations: declared)
    assert_equal own.sub("<x:a>", "<x:a#{declared}>").sub('"3"', '"13"'), first
    assert_equal other.sub("<x:a", "<x:a#{declared}"), second

    # Each declaration of the root that the writer does not have is written with each anchor that has none itself.
    declared = %( xmlns:a="urn:日本" xmlns:q='urn:"q"' mc:Ignorable="q" xmlns:mc="urn:mc" xmlns="urn:none")
    assert_equal ["<a#{declared}/>", %(<b#{declared.sub(/ xmlns:q='[^']*'/, "")} xmlns:q='urn:"q"'/>), %(<c#{declared} xmlns:c="urn:c"><d xmlns="urn:d"/></c>)],
                 anchors_of("<a/>", %(<b xmlns:q='urn:"q"'/>), '<c xmlns:c="urn:c"><d xmlns="urn:d"/></c>', declarations: "#{declared} other='1'")
  end

  test "an anchor with something that has no meaning in another drawing is not kept, and the others are" do
    chart = Xlsxrb::Ooxml::KeptParts::CHART_NAMESPACE
    kept = [%(<a><graphicData uri="#{chart}"/></a>), '<a r:id="rId1"/>', '<a><cNvPr id="08"/><b id="x"/></a>', "<a><stCxn idx='0' id='3'/></a>"]
    assert_equal [kept[0], '<a r:id="newrId1"/>', '<a><cNvPr id="18"/><b id="x"/></a>', "<a><stCxn idx='0' id='13'/></a>"], anchors_of(*kept)
    assert_equal ["<a><stCxn id='5'/></a>", "<a></a>"], anchors_of("<a><stCxn id='5'/></a>", "<a><endCxn id='7'/></a>")
    ['<graphicData uri="urn:diagram"/>', "<graphicData/>", '<b spid="_x0000_s1025"/>', '<b r:id=""/>', '<b r:id="a&amp;b"/>', '<b q:id="1"/>', '<b xmlns:q="urn:1"/><b xmlns:q="urn:2"/>',
     '<cNvPr id="x"/>', '<cNvPr id=""/>', '<cNvPr id="12345678901"/>', '<stCxn id="3"></stCxn>', '<endCxn idx="1"/>', '<endCxn id="x"/>', '<endCxn id="12345678901"/>'].each do |content|
      assert_equal ["<b/>", nil, "<c/>"], anchors_of("<b/>", "<a>#{content}</a>", "<c/>"), content
    end
    ["<a>", "<a b='<'/>", "</a>"].each { |content| assert_nil anchors_of(content), content }
  end

  test "the declarations of the root are not repeated beyond the size of the drawing" do
    { [30_000, 1] => true, [40_000, 1] => false, [40_000, 90_000] => true, [90_000, 1] => false }.each do |(declared, size), kept|
      anchors = anchors_of("<a>#{"x" * size}</a>", "<b/>", declarations: %( xmlns:q="#{"q" * declared}"))
      assert_equal kept, !anchors.nil?, [declared, size].inspect
    end
  end

  # Pictures, charts, and two shapes that a line connects, all in one group. The number of one is that of an object before it.
  def group_file
    charts = %w[One Two].map { |title| chart_part(title: "<c:rich><a:bodyPr/><a:p><a:r><a:t>#{title}</a:t></a:r></a:p></c:rich>", extra: '<c:extLst><c:ext uri="{A}"/></c:extLst>') }
    members = [frame(10, "rId8"), shape(7, "A"), connector(9, 7, 8), shape(8, "B"), picture(11, "rId3"), picture(12, "rId3"), frame(13, "rId7")]
    with_drawing(anchor(shape(7, "First")), anchor(frame(4, "rId8")), anchor(group(6, *members)),
                 rels: [["rId3", "image", "../media/image1.PNG"], ["rId7", "chart", "../charts/chart1.xml"], ["rId8", "chart", "../charts/chart2.xml"]],
                 parts: { "xl/media/image1.PNG" => PNG, "xl/charts/chart1.xml" => charts[0], "xl/charts/chart2.xml" => charts[1] })
  end

  # The titles of the charts in the order of their frames in the drawing.
  def chart_titles(parts)
    targets = parts["xl/drawings/_rels/drawing1.xml.rels"].scan(/Id="([^"]*)"[^>]*Target="([^"]*)"/).to_h
    parts["xl/drawings/drawing1.xml"].scan(/<c:chart [^>]*r:id="([^"]*)"/).flatten.map { |id| parts["xl/#{targets.fetch(id).delete_prefix("../")}"][%r{<a:t>([^<]*)</a:t>}, 1] }
  end

  test "a group with pictures, shapes, and charts is written with each of them in its place" do
    workbook = read(group_file)
    parts = parts_of(Xlsxrb.write(workbook))
    assert_equal %w[Two Two One], chart_titles(parts)
    assert_equal(3, parts.values.count { |xml| xml.b.include?('uri="{A}"') })
    assert_equal 4, parts["xl/drawings/_rels/drawing1.xml.rels"].scan("<Relationship ").size
    assert_equal ["xl/media/image1.PNG"], parts.keys.grep(/media/)

    # The order of the members in the sheet does not matter, and a chart in it can have a new title.
    charts = workbook[0].charts
    charts = [charts[0], charts[1].with(title: "New"), charts[2]].reverse
    parts = parts_of(Xlsxrb.write(with_sheet(workbook, shapes: workbook[0].shapes.reverse, charts: charts)))
    assert_include parts["xl/drawings/drawing1.xml"], "<xdr:grpSp>"
    assert_equal %w[Two New One], chart_titles(parts)

    # Each object has a number of its own, and the line follows the numbers of its shapes.
    drawing = drawing_of(workbook)
    numbers = drawing.scan(/<xdr:cNvPr id="(\d+)" name="([^"]*)"/).to_h(&:reverse)
    assert_equal drawing.scan("<xdr:cNvPr ").size, drawing.scan(/<xdr:cNvPr id="(\d+)"/).uniq.size
    assert_not_equal numbers["First"], numbers["A"]
    assert_include drawing, %(<a:stCxn id="#{numbers["A"]}" idx="3"/><a:endCxn id="#{numbers["B"]}" idx="1"/>)
  end

  GIF = "GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xFF\xFF\xFF!\xF9\x04\x01\x00\x00\x00\x00,\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02D\x01\x00;".b.freeze

  # A workbook with two pictures on a sheet, one behind it, and one in its header, in parts with the given names.
  def picture_file(names = {})
    bytes = Xlsxrb.write do |b|
      b.sheet("S") do |s|
        s.image(PNG)
        s.image(GIF, from_column: 3)
        s.background_image = { data: PNG }
        s.header_footer(odd_header: "&L&G")
        s.header_footer_image(PNG, position: :left_header)
      end
    end
    parts = parts_of(bytes).to_h do |part, text|
      names.each { |old, name| text = text.gsub("media/#{old}\"", "media/#{name.gsub("&", "&amp;")}\"") } if part.end_with?(".rels")
      [part.sub(%r{(?<=media/).*}) { |old| names.fetch(old, old) }, text]
    end
    out = StringIO.new("".b)
    Xlsxrb::Ooxml::ZipWriter.open(out) { |zip| parts.each { |name, data| zip.add_binary_entry(name, data) } }
    out.string
  end

  def media_of(workbook)
    parts_of(Xlsxrb.write(workbook)).select { |name, _| name.include?("media/") }.to_h { |name, data| [name.delete_prefix("xl/media/"), data.b] }
  end

  # The names of the pictures of a sheet: those on it, the one behind it, and those in its header and its footer.
  def picture_names(workbook)
    sheet = workbook[0]
    [*sheet.images, sheet.background_image, *sheet.header_footer_images].map(&:filename)
  end

  test "the pictures of a loaded workbook keep the names of their parts" do
    names = { "image1.png" => "Logo%20(1)&co.PNG", "image2.gif" => "image1.gif", "sheet1_bg.png" => "back_ground-1.png", "hf_image1.png" => "image7.png" }
    workbook = read(picture_file(names))
    assert_equal names.values, picture_names(workbook)
    # Also with pictures that are written from their attributes, in another place, and after a sheet that is new.
    moved = with_sheet(workbook, images: [workbook[0].images[0].with(from_column: 2), workbook[0].images[1].with(description: "D")])
    [workbook, moved].each do |book|
      assert_equal names.values.sort, media_of(book).keys.sort
      assert_equal book, read(Xlsxrb.write(book))
    end
    later = workbook.with(sheets: [Xlsxrb::Elements::Worksheet.new(name: "New"), *workbook.sheets])
    assert_equal names.values.sort, media_of(later).keys.sort

    # A picture in several places is in the file once, and the same picture under two names twice, as in the loaded file.
    shared = read(picture_file("image1.png" => "a.png", "sheet1_bg.png" => "a.png", "hf_image1.png" => "b.png"))
    assert_equal %w[a.png b.png image2.gif], media_of(shared).keys.sort
    assert_equal shared, read(Xlsxrb.write(shared))

    # A picture in a chart keeps its name too, and the workbooks that are built or made have the names of this library.
    fill = '<c:spPr><a:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr>'
    chart = read(chart_file(chart_part(extra: fill), rels: [["rId4", "image", "../media/wood.png"]], parts: { "xl/media/wood.png" => PNG }))
    assert_equal %w[wood.png], media_of(chart).keys
    assert_equal %w[hf_image1.png image1.png image2.gif sheet1_bg.png], media_of(plain(workbook)).keys.sort
  end

  test "a picture of a loaded workbook gets a new name if another has it or a part cannot have it" do
    workbook = read(picture_file)
    image = Xlsxrb::Elements::Image.new(filename: "image1.png", data: PNG)
    written = ->(*images) { media_of(with_sheet(workbook, images: images)).except("sheet1_bg.png", "hf_image1.png") }
    other = "#{PNG}x".b
    third = "#{PNG}y".b

    # The names of parts are compared without regard to case. The new name is one that no picture has.
    assert_equal({ "image1.png" => PNG, "image3.png" => other, "image2.png" => third }, written.call(image, image.with(filename: "IMAGE1.PNG", data: other), image.with(filename: "image2.png", data: third)))
    ["a b.png", "\u{56FE}.png", "a/b.png", "a\\b.png", "a%2Fb.png", "a%5cb.png", "%61.png", "%0A.png", "a%.png", "a%zz.png", "a?b.png", "a#b.png", "a\"b.png", "a<b.png", "#{"a" * 252}.png", "\xFF.png"].each do |name|
      assert_equal({ "image2.png" => other, "image1.png" => PNG }, written.call(image.with(filename: name, data: other), image), name.inspect)
    end
    %w[a%20b.png %E5%9B%BE.png a!$&'()*+,;=:@~_-.png a..png].each { |name| assert_equal({ name => other }, written.call(image.with(filename: name, data: other)), name) }
    # The names that this library gives are looked for as well.
    named = with_sheet(workbook, images: [image.with(filename: "sheet1_bg.png", data: other), image.with(filename: "hf_image1.png", data: third)],
                                 background_image: { data: PNG, extension: "png" }, header_footer_images: [{ data: GIF, extension: "png", filename: "a.gif", position: :left_header }])
    assert_equal({ "sheet1_bg.png" => other, "hf_image1.png" => third, "image1.png" => PNG, "image2.png" => GIF }, media_of(named))
  end

  # The first anchor of the drawing of a workbook.
  def first_anchor(workbook)
    drawing_of(workbook)[%r{<xdr:(\w+Anchor)[ >].*?</xdr:\1>}].sub(%( xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"), "")
  end

  test "a shape in another place is written with the content that was read, in an anchor for that place" do
    link = '<a:hlinkClick r:id="rId5"/><a:extLst><a:ext uri="{A}"><a16:creationId xmlns:a16="urn:a16" id="{B}"/></a:ext></a:extLst>'
    turned = shape(3, "One", STYLE, link: link).sub("<a:xfrm>", '<a:xfrm rot="600000" flipH="1">')
    workbook = read(with_drawing(anchor(turned).sub("<xdr:clientData/>", '<xdr:clientData fPrintsWithSheet="0"/>'), anchor(connector(9, 3, 3)), rels: [["rId5", "hyperlink", "https://example.com/", "External"]]))
    shape = workbook[0].shapes.first
    content = "#{turned.sub('<a:off x="0" y="0"/><a:ext cx="9" cy="9"/>', "").sub("rId5", "rId1")}<xdr:clientData fPrintsWithSheet=\"0\"/>"

    moved = shape.with(from_column: 2, to_column: 6)
    changed = with_sheet(workbook, shapes: [moved])
    assert_equal "<xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" \
                 "<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>#{content}</xdr:twoCellAnchor>", first_anchor(changed)
    assert_include drawing_of(changed), '<a:stCxn id="3" idx="3"/>'
    assert_equal moved, read(Xlsxrb.write(changed))[0].shapes.first

    sized = shape.with(width_emu: 900_000, height_emu: 450_000)
    assert_equal "<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" \
                 "<xdr:ext cx=\"900000\" cy=\"450000\"/>#{content}</xdr:oneCellAnchor>", first_anchor(with_sheet(workbook, shapes: [sized]))

    # The content stays through several changes of the place, back to the first one, and to another sheet.
    back = sized.with(from_row: 7).with(from_row: 1, to_column: 3, to_row: 4, to_column_offset: 0, to_row_offset: 0, width_emu: nil, height_emu: nil)
    assert_equal shape, back
    assert_include first_anchor(with_sheet(workbook, shapes: [back])), content
    elsewhere = with_sheet(with_sheet(workbook, shapes: []), 1, shapes: [moved])
    assert_include parts_of(Xlsxrb.write(elsewhere))["xl/drawings/drawing2.xml"], content

    # Another change, before or after, and another workbook give an object that is written from its attributes.
    [moved.with(name: "New", discard_unsupported: true), shape.with(name: "New", discard_unsupported: true).with(from_column: 0), shape.with(from_column: 0, name: "New", discard_unsupported: true)].each do |other|
      assert_not_include drawing_of(with_sheet(workbook, shapes: [other])), "a16:creationId"
    end
    assert_not_include drawing_of(plain(changed)), "a16:creationId"
  end

  test "a picture in another place is written with the content that was read, and its size" do
    content = framed_picture(4, "rId3").sub('name="P4"/>', 'name="P4"><a:hlinkClick r:id="rId5"/></xdr:cNvPr>')
    workbook = read(with_drawing(anchor(content), rels: [["rId3", "image", "../media/image1.png"], ["rId5", "hyperlink", "https://example.com/", "External"]], parts: { "xl/media/image1.png" => PNG }))
    image = workbook[0].images.first
    assert_equal [9, 9], [image.width_emu, image.height_emu]
    { image.with(from_column: 0, from_row_offset: 1.5) => [9, 9], image.with(width_emu: 500, height_emu: 700) => [500, 700], image.with(edit_as: :absolute) => [9, 9],
      image.with(width_emu: 20, to_column: 9, height_emu: nil) => [20, 0] }.each do |moved, (width, height)|
      changed = with_sheet(workbook, images: [moved])
      written = first_anchor(changed)
      ['<a:prstDash val="dash"/>', '<a:hlinkClick r:id="rId1"/>', "<a:off x=\"0\" y=\"0\"/><a:ext cx=\"#{width}\" cy=\"#{height}\"/>"].each { |text| assert_include written, text }
      result = read(Xlsxrb.write(changed))[0].images.first
      assert_equal moved.to_h.merge(filename: result.filename, height_emu: height), result.to_h
    end
    unsized = image.with(width_emu: nil, height_emu: nil, to_column: 5)
    written = first_anchor(with_sheet(workbook, images: [unsized]))
    assert_include written, "<a:xfrm></a:xfrm>"
    assert_include written, "prstDash"

    # A picture that states no size gets one from its anchor only.
    workbook = read(with_drawing(anchor(content.sub(%r{<a:xfrm>.*?</a:xfrm>}, "").sub(/<a:hlinkClick[^>]*>/, "")), rels: [["rId3", "image", "../media/image1.png"]], parts: { "xl/media/image1.png" => PNG }))
    image = workbook[0].images.first
    assert_nil image.width_emu
    { { from_column: 0 } => true, { width_emu: 5, height_emu: 6 } => true, { width_emu: 5, height_emu: 6, to_column: 7 } => false }.each do |changes, kept|
      moved = image.with(discard_unsupported: true, **changes)
      changed = with_sheet(workbook, images: [moved])
      assert_equal kept, first_anchor(changed).include?("prstDash"), changes.inspect
      result = read(Xlsxrb.write(changed))[0].images.first
      assert_equal moved.to_h.merge(filename: result.filename), result.to_h
    end
  end

  test "an object is written from its attributes in another place if its anchor has more than it" do
    one = shape(7, "A")
    { anchor(group(6, one)) => false, anchor("<mc:AlternateContent xmlns:mc=\"urn:mc\"><mc:Choice>#{one}</mc:Choice></mc:AlternateContent>") => false,
      anchor(one).sub("<xdr:twoCellAnchor>", '<xdr:twoCellAnchor xmlns:q="urn:q">') => false, anchor(one).sub('<a:off x="0" y="0"/>', '<a:off x="0" y="0"></a:off>') => false,
      anchor(one).sub('<a:off x="0" y="0"/>', '<a:off x="1in" y="0"/>') => false, anchor(one).sub("<xdr:twoCellAnchor>", '<xdr:twoCellAnchor editAs="absolute">') => true }.each do |xml, kept|
      workbook = read(with_drawing(xml))
      moved = workbook[0].shapes.first.with(from_column: 0, discard_unsupported: !kept)
      assert_equal kept, drawing_of(with_sheet(workbook, shapes: [moved])).include?("<xdr:style>"), xml
      assert_include drawing_of(workbook), "<xdr:style>"
    end
  end

  test "an object of an anchor with a position in the sheet has the size of the anchor, and gets one at a cell" do
    place = lambda do |content, client_data = "<xdr:clientData/>"|
      "<xdr:absoluteAnchor><xdr:pos x=\"5\" y=\"6\"/><xdr:ext cx=\"70\" cy=\"80\"/>#{content}#{client_data}</xdr:absoluteAnchor>"
    end
    workbook = read(with_drawing(anchor(shape(2, "Before")), place.call(shape(3, "One"), '<xdr:clientData fPrintsWithSheet="0"/>'), place.call(picture(4, "rId3")), place.call(frame(5, "rId7")),
                                 rels: [["rId3", "image", "../media/image1.png"], ["rId7", "chart", "../charts/chart1.xml"]], parts: { "xl/media/image1.png" => PNG, "xl/charts/chart1.xml" => chart_part }))
    sheet = workbook[0]
    shape = sheet.shapes[1]
    assert_equal [true, false], [sheet.shapes[0].prints_with_sheet?, shape.prints_with_sheet?]
    [shape, sheet.images[0], sheet.charts[0]].each do |object|
      assert_equal [0, 0, nil, nil, 70, 80], [object.from_column.to_i, object.from_row.to_i, object.to_column, object.to_row, object.width_emu, object.height_emu], object.class.name
    end
    assert_equal 3, drawing_of(workbook).scan('<xdr:pos x="5" y="6"/>').size

    changed = with_sheet(workbook, shapes: [sheet.shapes[0], shape.with(from_column: 2)], images: [sheet.images[0].with(from_row: 3)])
    written = drawing_of(changed)
    assert_equal 1, written.scan("<xdr:absoluteAnchor").size
    assert_match(%r{<xdr:oneCellAnchor[^>]*><xdr:from><xdr:col>2</xdr:col>.*?</xdr:from><xdr:ext cx="70" cy="80"/><xdr:sp .*?<xdr:style>}, written)
    assert_match(%r{<xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="70" cy="80"/><xdr:pic>}, written)
  end

  test "what the root of a drawing declares is declared by the anchor of a moved object" do
    declared = %( xmlns:mc="urn:mc" xmlns:q='urn:"q"' mc:Ignorable="q")
    moved = lambda do |declarations|
      workbook = read(with_drawing(anchor(shape(3, "One", "#{STYLE}<!-- 日本 -->")), declarations: declarations))
      first_anchor(with_sheet(workbook, shapes: [workbook[0].shapes.first.with(from_column: 0)]))
    end
    assert_match(/\A<xdr:twoCellAnchor [^>]*xmlns:mc="urn:mc" xmlns:q="urn:&quot;q&quot;" mc:Ignorable="q">.*<!-- 日本 -->/, moved.call(declared))
    assert_not_include moved.call(' xmlns:q="urn:a&amp;b"'), "<xdr:style>"
  end

  test "a changed object keeps its number, so that a line stays connected with it" do
    workbook = read(with_drawing(anchor(picture(21, "rId3")), anchor(connector(9, 21, 22)), anchor(frame(22, "rId7")), anchor(shape(3, "S")),
                                 rels: [["rId3", "image", "../media/image1.png"], ["rId7", "chart", "../charts/chart1.xml"]], parts: { "xl/media/image1.png" => PNG, "xl/charts/chart1.xml" => chart_part }))
    sheet = workbook[0]
    changed = with_sheet(workbook, images: [sheet.images[0].with(to_column: 9)], charts: [sheet.charts[0].with(to_column: 8)], shapes: [sheet.shapes[0].with(preset: :ellipse, discard_unsupported: true)])
    drawing = drawing_of(changed)
    assert_equal %w[21 9 22 3], drawing.scan(/<xdr:cNvPr id="(\d+)"/).flatten
    assert_include drawing, '<a:stCxn id="21" idx="3"/><a:endCxn id="22" idx="1"/>'
    assert_equal %w[9 3 8 3], drawing.scan(%r{<xdr:to><xdr:col>(\d+)</xdr:col>}).flatten
    assert_include drawing, 'prst="ellipse"'
  end

  test "an object that moves to a sheet with a drawing goes behind its objects, and the lines of another file stay out" do
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(shape(4, "Two"))))
    parts = Xlsxrb::Ooxml::ZipReader.open(Xlsxrb.write(with_sheet(workbook, 1, shapes: [workbook[0].shapes[1].with(name: "Three", discard_unsupported: true)]))) { |zip| zip.entry_names.to_h { |name| [name, zip.read_entry(name)] } }
    both = read(rewrite(Xlsxrb.write(with_sheet(workbook, 1, shapes: workbook[0].shapes.last(1))), { "xl/drawings/drawing2.xml" => parts["xl/drawings/drawing2.xml"] }))
    moved = parts_of(Xlsxrb.write(with_sheet(both, 1, shapes: [both[0].shapes[0], *both[1].shapes])))["xl/drawings/drawing2.xml"]
    assert_equal %w[Three One], moved.scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten

    lines = read(with_drawing(anchor(shape(3, "One")), anchor(connector(9, 3, 3))))
    assert_not_include drawing_of(workbook.with(sheets: [lines[0]])), "Line 9"
    assert_include drawing_of(lines), "Line 9"
  end

  test "a graphic of another kind is left out, and the objects around it are kept" do
    diagram = frame(8, "rId3").sub("drawingml/2006/chart\"><c:chart", "drawingml/2006/diagram\"><c:chart")
    workbook = read(with_drawing(anchor(shape(3, "One")), anchor(diagram), anchor(shape(4, "Two"))))
    assert_equal %w[One Two], drawing_of(workbook).scan(/<xdr:cNvPr [^>]*name="([^"]*)"/).flatten
  end

  test "a drawing that cannot be split safely is written from the attributes" do
    [->(xml) { xml.sub(%(xmlns:c=), %(xmlns:q="urn:q" xmlns:c=)).sub("<xdr:clientData/>", '<xdr:clientData xmlns:q="urn:other"/>') },
     ->(xml) { xml.sub('encoding="UTF-8"', 'encoding="Shift_JIS"') },
     ->(xml) { xml.sub("<xdr:spPr>", '<xdr:spPr><a:extLst><a:ext uri="x"><b:compatExt xmlns:b="urn:b" spid="_x0000_s1"/></a:ext></a:extLst>') },
     ->(xml) { xml.sub(REL, REL.sub("2006/", "2006&#47;")) },
     ->(xml) { xml.sub("xmlns:c=", "xmlns:long=\"#{"x" * 70_000}\" xmlns:c=") }].each_with_index do |edit, index|
      xml = edit.call(drawing(anchor(shape(3, "One")), anchor(shape(4, "Two"))))
      workbook = read(file({ "xl/drawings/drawing1.xml" => xml }))
      assert_equal %w[One Two], workbook[0].shapes.map(&:name)
      assert_not_include drawing_of(workbook).split("Two").first, "<xdr:style>", index
    end
  end

  test "a part with two root elements, with none, or with text around the root is not kept" do
    chart = lambda do |style|
      rels = [["rId1", Xlsxrb::Ooxml::KeptParts::CHART_STYLE, "style1.xml"]]
      parts_of(Xlsxrb.write(read(chart_file(chart_part(extra: "<c:extLst><c:ext uri=\"{A}\"/></c:extLst>"), rels: rels, parts: { "xl/charts/style1.xml" => style }))))
    end
    [CHART_STYLE, "<!-- one -->\n#{CHART_STYLE}\n", CHART_STYLE.sub("/>", "></cs:chartStyle>")].each do |style|
      assert_equal style.strip, chart.call(style)["xl/charts/style1.xml"].sub(/\A<\?xml.*?\?>\s*/, "").strip
    end
    ["", "<!-- none -->", CHART_STYLE * 2, "#{CHART_STYLE}x", CHART_STYLE.sub("/>", "></cs:chartStyle>") * 2, "x#{CHART_STYLE}", "#{CHART_STYLE}<!-- end -->"].each do |style|
      written = chart.call(style)
      assert_false written.key?("xl/charts/style1.xml"), style
      assert_not_include written["xl/charts/chart1.xml"], 'uri="{A}"', style
    end
  end

  test "the time to load and to write many charts grows with their number only" do
    omit "the runtime checks take most of the time" if defined?(RBS::Test)
    count = 1500
    bytes = with_drawing(*(1..count).map { |id| anchor(frame(id, "rId#{id}")) }, rels: (1..count).map { |id| ["rId#{id}", "chart", "../charts/chart#{id}.xml"] },
                                                                                 parts: (1..count).to_h { |id| ["xl/charts/chart#{id}.xml", chart_part] })
    workbook = read(bytes)
    [workbook, without_kept_parts(workbook)].each do |written|
      start = Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID)
      Xlsxrb.write(written)
      assert_operator Process.clock_gettime(Process::CLOCK_PROCESS_CPUTIME_ID) - start, :<, 3.0
    end
  end

  test "text that looks like tags, other quotes, and characters of several bytes are kept" do
    text = '<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>日本語 &lt;xdr:sp&gt; 😀</a:t></a:r></a:p></xdr:txBody><!-- <xdr:cNvPr id="77"> -->'
    kept = anchor(shape(3, "名前 >", STYLE + text).sub('id="3"', "id = '3'"))
    written = drawing_of(read(with_drawing(kept)))
    assert_include written, kept.delete_prefix("<xdr:twoCellAnchor>")
  end

  test "the elements of a Strict file are written with the namespaces of the rest of the file" do
    bytes = chart_file.then do |data|
      parts = Xlsxrb::Ooxml::ZipReader.open(data) { |zip| %w[xl/drawings/drawing1.xml xl/charts/chart9.xml].to_h { |name| [name, zip.read_entry(name)] } }
      rewrite(data, parts.transform_values do |xml|
        xml.gsub("http://schemas.openxmlformats.org/drawingml/2006/", "http://purl.oclc.org/ooxml/drawingml/").gsub(REL, "http://purl.oclc.org/ooxml/officeDocument/relationships")
      end)
    end
    bytes = rewrite(bytes, { "xl/drawings/_rels/drawing1.xml.rels" => relationships(["rId7", "http://purl.oclc.org/ooxml/officeDocument/relationships/chart", "../charts/chart9.xml"]) })
    parts = parts_of(Xlsxrb.write(read(bytes)))
    assert_include parts["xl/charts/chart1.xml"], "<c:f>Data!$A$1</c:f>"
    assert_include parts["xl/drawings/drawing1.xml"], %(<xdr:twoCellAnchor xmlns:c="#{Xlsxrb::Ooxml::KeptParts::CHART_NAMESPACE}">)
    assert_empty(parts.values.select { |data| data.b.include?("purl.oclc.org/ooxml") })
  end

  test "the cached values of a chart have a date and a time as the number of the cell" do
    { false => 0, true => 1462 }.each do |date1904, offset|
      built = Xlsxrb.build do |workbook|
        workbook.workbook_properties(date1904: date1904)
        workbook.sheet("D") do |sheet|
          sheet.row([1, 2])
          sheet.chart(type: :line, series: [{ categories: "D!$A$1:$A$1", values: "D!$B$1:$B$1" }])
        end
      end
      loaded = read(Xlsxrb.write(built))
      formula = Xlsxrb.formula("TODAY()", cached_value: Date.new(2027, 3, 4))
      { Date.new(2027, 3, 4) => 46_450, Time.utc(2027, 3, 4, 12) => 46_450.5, DateTime.new(2027, 3, 4, 12) => 46_450.5, formula => 46_450 }.each do |value, serial|
        sheet = loaded.sheets[0]
        row = sheet.rows[0]
        changed = loaded.with(sheets: [sheet.with(rows: [row.with(cells: row.cells.map { |cell| cell.with(value: value) })])])
        [changed, without_kept_parts(changed)].each do |workbook|
          cached = parts_of(Xlsxrb.write(workbook)).fetch("xl/charts/chart1.xml").scan(%r{<c:v>([^<]*)</c:v>}).flatten.last(2)
          assert_equal([serial - offset] * 2, cached.map(&:to_f), value.inspect)
        end
      end
    end
  end

  test "a chart is written as it was read under the new name of a sheet" do
    extra = '<c:extLst><c:ext uri="{A}" xmlns:c15="urn:c15"><c15:fullRef><c15:sqref>Data!$B$2:$B$9</c15:sqref></c15:fullRef><c15:f>[1]Data!$A$1</c15:f></c:ext></c:extLst>'
    bytes = chart_file(chart_part(extra: extra), rels: [["rId3", "http://schemas.microsoft.com/office/2011/relationships/chartStyle", "style9.xml"]], parts: { "xl/charts/style9.xml" => CHART_STYLE })
    workbook = read(bytes)
    before = parts_of(Xlsxrb.write(workbook))
    renamed = workbook.rename_sheet("Data", "R&D's")
    after = parts_of(Xlsxrb.write(renamed))
    name = "&apos;R&amp;D&apos;&apos;s&apos;"
    chart = "xl/charts/chart1.xml"
    assert_equal before[chart].gsub(/(?<!\])Data!/, "#{name}!"), after[chart]
    assert_equal 4, before[chart].scan("Data!").size
    assert_equal 3, after[chart].scan(name).size
    assert_equal before.except(chart, "xl/workbook.xml"), after.except(chart, "xl/workbook.xml")
    assert_equal "'R&D''s'!$B$2:$B$3", renamed[0].charts.first.series.first.values

    # The cached values follow the cells of the sheet under its new name.
    rows = renamed[0].rows.first(1) + [renamed[0].rows[1].with(cells: [renamed[0].rows[1].cells[1].with(value: 7)])]
    assert_include parts_of(Xlsxrb.write(with_sheet(renamed, rows: rows)))[chart], '<c:pt idx="0"><c:v>7</c:v></c:pt>'
    # An object that names no sheet is the same one afterwards.
    assert_same workbook[0].charts.first, workbook.rename_sheet("Other", "New")[0].charts.first
  end

  test "the pivot tables and their cache are written as they were read under the new name of the source" do
    workbook = read(pivot_file)
    before = parts_of(Xlsxrb.write(workbook))
    renamed = workbook.rename_sheet("Data", "Q&A 1")
    after = parts_of(Xlsxrb.write(renamed))
    cache = "xl/pivotCache/pivotCacheDefinition1.xml"
    assert_equal before[cache].sub('sheet="Data"', 'sheet="Q&amp;A 1"'), after[cache]
    assert_include before[cache], 'sheet="Data"'
    assert_equal before.except(cache, "xl/workbook.xml"), after.except(cache, "xl/workbook.xml")
    assert_equal ["'Q&A 1'!A1:B3"] * 2, renamed[1].pivot_tables.map(&:source_ref)

    # The source is read again only if its rows are other ones, before or after the new name.
    refreshed = ->(changed) { parts_of(Xlsxrb.write(changed))[cache].include?('refreshOnLoad="1"') }
    rows = workbook[0].rows.first(2)
    assert_true refreshed.call(with_sheet(workbook, rows: rows).rename_sheet("Data", "New"))
    assert_true refreshed.call(with_sheet(renamed, rows: rows))
    assert_false refreshed.call(renamed.rename_sheet("Pivot", "Table").rename_sheet(0, "Data"))
  end

  test "formulas with the new name of a sheet do not count as other values of the cells" do
    workbook = Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        s.row(%w[Region Amount])
        s.row(["North", Xlsxrb.formula("Data!C2", cached_value: 1)])
      end
      b.sheet("Pivot") { |s| s.pivot_table("Data!A1:B2", row_fields: [0], data_fields: [{ field: 1 }], destination: "A3") }
    end
    cache = "xl/pivotCache/pivotCacheDefinition1.xml"
    bytes = Xlsxrb.write(workbook)
    bytes = rewrite(bytes, { cache => parts_of(bytes)[cache].sub(' refreshOnLoad="1"', "") })
    renamed = read(bytes).rename_sheet("Data", "New")
    assert_equal "New!C2", renamed[0]["B2"].formula_expression
    assert_not_include parts_of(Xlsxrb.write(renamed))[cache], "refreshOnLoad"
  end

  test "the chart of a pivot table is written as it was read under the new name of its sheet" do
    ["[Book.xlsx]Pivot!Sales", "[Book.xlsx]'Pivot'!Sales"].zip(["[Book.xlsx]It's &amp;!Sales", "[Book.xlsx]'It''s &amp;'!Sales"]).each do |name, expected|
      built = pivot_workbook
      chart = Xlsxrb.build { |b| b.sheet("S") { |s| s.chart(:column, series: [{ values: "Data!$B$2:$B$3" }]) } }[0].charts
      bytes = Xlsxrb.write(with_sheet(built, 1, charts: chart, pivot_tables: [built[1].pivot_tables.first.with(name: "Sales")]))
      part = parts_of(bytes)["xl/charts/chart1.xml"]
      workbook = read(rewrite(bytes, { "xl/charts/chart1.xml" => part.sub("<c:chart>", "<c:pivotSource><c:name>#{name}</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart>") }))
      # The apostrophes and the sign are given as references.
      written = parts_of(Xlsxrb.write(workbook.rename_sheet("Pivot", "It's &")))["xl/charts/chart1.xml"]
      assert_include written.gsub("&apos;", "'"), "<c:pivotSource><c:name>#{expected}</c:name>"
    end
  end

  test "shapes, groups, and lines are written as they were read under the new name of a sheet" do
    linked = shape(7, "A", link: '<a:hlinkClick r:id="rId5"/>').sub('textlink=""', 'textlink="Data!$A$1"')
    bytes = with_drawing(anchor(linked), anchor(group(6, shape(8, "B").sub('textlink=""', "textlink='Data!$A$2'"), shape(9, "C"))), anchor(connector(10, 7, 8)),
                         anchor(shape(11, "D", link: '<a:hlinkClick r:id="rId6"/>')),
                         rels: [["rId5", "hyperlink", "#Data!A1"], ["rId6", "hyperlink", "#Other!A1"]])
    workbook = read(bytes)
    before = parts_of(Xlsxrb.write(workbook))
    renamed = workbook.rename_sheet("Data", "My Data")
    after = parts_of(Xlsxrb.write(renamed))
    drawing = "xl/drawings/drawing1.xml"
    assert_equal before[drawing].gsub(/textlink=(["'])Data!(\$A\$\d)\1/, 'textlink="&apos;My Data&apos;!\2"'), after[drawing]
    assert_include after[drawing], "<xdr:grpSp>"
    assert_equal 2, after[drawing].scan("My Data").size
    links = "xl/drawings/_rels/drawing1.xml.rels"
    assert_equal(["#&apos;My Data&apos;!A1", "#Other!A1"], after[links].scan(/Target="([^"]*)"/).flatten.map { |target| target.gsub("'", "&apos;") })
    assert_equal ["'My Data'!$A$1", "'My Data'!$A$2"], renamed[0].shapes.first(2).map(&:text_link)

    # A moved shape and one in another sheet have the new name too.
    moved = with_sheet(workbook, shapes: [workbook[0].shapes[0].with(from_row: 2)]).rename_sheet("Data", "New")
    assert_include drawing_of(moved), 'textlink="New!$A$1"><xdr:nvSpPr><xdr:cNvPr id="7" name="A"><a:hlinkClick'
    assert_include drawing_of(moved), "<xdr:style>"
  end

  test "a renamed workbook does not take what was kept of another one" do
    chart = read(chart_file(chart_part(extra: '<c:extLst><c:ext uri="{A}"/></c:extLst>')))[0].charts
    workbook = with_sheet(read(file({})), charts: chart, shapes: []).rename_sheet("Data", "New")
    written = parts_of(Xlsxrb.write(workbook))["xl/charts/chart1.xml"]
    assert_not_include written, 'uri="{A}"'
    assert_include written, "<c:f>New!$B$2:$B$3</c:f>"
  end
end
