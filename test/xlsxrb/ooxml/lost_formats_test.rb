# frozen_string_literal: true

require "test_helper"

# What `with` of a loaded image, shape, chart, or pivot table loses, and the error about it (ADR 0065).
class LostFormatsTest < Test::Unit::TestCase
  PNG = ["89504E470D0A1A0A0000000D4948445200000001000000010802000000907753DE0000000C49444154" \
         "08D763F8CFC0000000020001E221BC330000000049454E44AE426082"].pack("H*").freeze
  DRAWING = "xl/drawings/drawing1.xml"
  CHART = "xl/charts/chart1.xml"
  PIVOT = "xl/pivotTables/pivotTable1.xml"
  CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
  LINKS = "xl/drawings/_rels/drawing1.xml.rels"
  MORE_NAMESPACES = 'xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" ' \
                    'xmlns:c16r3="http://schemas.microsoft.com/office/drawing/2017/03/chart" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ' \
                    'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" ' \
                    'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"'
  RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
  LINE = "<a:ln w=\"12700\">#{RED}</a:ln>".freeze
  EFFECTS = '<a:effectLst><a:softEdge rad="9"/></a:effectLst>'
  GRADIENT = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="00FF00"/></a:gs></a:gsLst></a:gradFill>'
  # The places in the parts that a format is put at.
  SHAPE_LINE = "#{LINE}</xdr:spPr><xdr:txBody>".freeze
  PICTURE_LINE = "#{LINE}</xdr:spPr></xdr:pic>".freeze
  PICTURE = '<a:blip r:embed="rId1"/>'
  SERIES_LOOK = "#{RED}</c:spPr><c:dLbls>".freeze
  AXIS_END = '<c:crossAx val="1"/>'
  SERIES_END = "</c:ser>"
  LABELS = "<c:dLbls>"
  LABELS_END = "</c:dLbls>"
  CHART_END = "</c:chart></c:chartSpace>"
  PIVOT_END = "</pivotTableDefinition>"
  CATEGORIES = %r{<c:cat>.*?</c:cat>}

  def self.extension(content)
    %(<c:extLst><c:ext uri="{00000000-0000-0000-0000-000000000000}">#{content}</c:ext></c:extLst>)
  end

  def self.text(font, body = "")
    %(<c:txPr><a:bodyPr#{body}/><a:lstStyle/><a:p><a:pPr><a:defRPr#{font}</a:pPr></a:p></c:txPr>)
  end

  # The formats that are lost: the place, what is there with the format, and the name in the message.
  LOST = {
    shape: [
      ["<xdr:txBody>", '<xdr:style><a:lnRef idx="1"/><a:fillRef idx="1"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></xdr:style><xdr:txBody>', "the theme style (xdr:style)"],
      ['name="Shape 1"/>', 'name="Shape 1"><a:hlinkClick r:id="rId9"/></xdr:cNvPr>', "the link (a:hlinkClick)"],
      ["<a:r><a:t>", '<a:r><a:rPr><a:hlinkClick r:id="rId9"/></a:rPr><a:t>', "the link (a:hlinkClick)"],
      [/<xdr:spPr>(?!.*<xdr:spPr>)/, '<xdr:spPr><a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm>', "the mirroring (flipH, flipV)"],
      [SHAPE_LINE, SHAPE_LINE.sub("</xdr:spPr>", "<a:sp3d><a:bevelT/></a:sp3d></xdr:spPr>"), "the depth (a:scene3d, a:sp3d)"],
      ["<a:p>", "<a:p><a:br/>", "a field or a line break of the text (a:fld, a:br)"],
      ["<a:lstStyle/>", '<a:lstStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></a:lstStyle>', "the bullets, the indents, or the line spacing of the text (a:pPr)"],
      ["<xdr:cNvSpPr/>", '<xdr:cNvSpPr><a:spLocks noChangeAspect="1"/></xdr:cNvSpPr>', "the locks (a:spLocks, a:picLocks)"],
      [SHAPE_LINE, SHAPE_LINE.sub("</xdr:spPr>", "<a:effectDag/></xdr:spPr>"), "an effect such as a shadow (a:effectLst)"],
      [SHAPE_LINE, SHAPE_LINE.sub(RED, GRADIENT), "a gradient, a pattern, a picture, or a shade of a fill or a line"],
      ["<a:r><a:t>", "<a:r><a:rPr><a:ln><a:noFill/></a:ln></a:rPr><a:t>", "a font, a case, a spacing, or a line of the text"]
    ],
    image: [
      [%r{<xdr:twoCellAnchor editAs="oneCell">.*?</xdr:to>(.*?)</xdr:twoCellAnchor>},
       '<xdr:absoluteAnchor><xdr:pos x="9" y="9"/><xdr:ext cx="99999" cy="99999"/>\\1</xdr:absoluteAnchor>', "the position in the sheet instead of at a cell (xdr:absoluteAnchor)"],
      [%r{(<xdr:pic>.*?</xdr:pic>)}, '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>\\1</xdr:grpSp>', "the group (xdr:grpSp)"],
      ['name=""/>', 'name=""><a:hlinkClick r:id="rId9"/></xdr:cNvPr>', "the link (a:hlinkClick)"],
      ['prst="rect"', 'prst="ellipse"', "the shape that the picture is cut to (a:prstGeom)"],
      ['<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', "<a:custGeom><a:pathLst/></a:custGeom>", "the shape that the picture is cut to (a:prstGeom)"],
      [PICTURE, PICTURE.sub("/>", "><a:grayscl/></a:blip>"), "the recoloring, the tiles, or the background of the picture (a:blipFill)"],
      [PICTURE, PICTURE.sub("/>", '><a:extLst><a:ext uri="{1}"><asvg:svgBlip r:embed="rId1"/></a:ext></a:extLst></a:blip>'), "the vector graphic of the picture (asvg:svgBlip)"],
      [PICTURE, PICTURE.sub("/>", '><a:extLst><a:ext uri="{1}"><a14:imgProps/></a:ext></a:extLst></a:blip>'), "the artistic effect of the picture (a14:imgProps)"],
      [PICTURE_LINE, PICTURE_LINE.sub("</a:ln>", '<a:prstDash val="dash"/></a:ln>'), "the dashes, the compound type, or the ends of a line (a:ln)"],
      [PICTURE_LINE, PICTURE_LINE.sub('"FF0000"/>', '"FF0000"><a:alpha val="50000"/></a:srgbClr>'), "a gradient, a pattern, a picture, or a shade of a fill or a line"],
      [PICTURE_LINE, PICTURE_LINE.sub("</a:ln>", "</a:ln>#{EFFECTS}"), "an effect such as a shadow (a:effectLst)"]
    ],
    chart: [
      ["</c:plotArea>", '<c:catAx><c:axId val="3"/><c:scaling/><c:delete val="0"/><c:axPos val="t"/><c:crossAx val="4"/></c:catAx></c:plotArea>', "a series, an axis, or a type of the plot (c:plotArea)"],
      [%r{<c:tx>.*?</c:tx>}, "<c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx>", "the cell that the title shows (c:strRef)"],
      [AXIS_END, "<c:title><c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx></c:title>#{AXIS_END}", "the cell that the title of an axis shows (c:strRef)"],
      [AXIS_END, "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>q</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"1\"/></c:title>#{AXIS_END}", "the overlap of the title of an axis (c:overlay)"],
      ["</a:p>", "</a:p><a:p><a:r><a:t>second</a:t></a:r></a:p>", "the parts of a text that has several (a:p, a:r)"],
      ["<a:r><a:t>T", '<a:pPr><a:defRPr sz="2000" b="0"/></a:pPr><a:r><a:t>T', "the font of a title or of a data label (a:defRPr, a:rPr)"],
      [LABELS, LABELS + text(' sz="900"/>', ' rot="5400000"'), "the turn of a text (a:bodyPr)"],
      [%r{<c:val>.*?</c:val>}, '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val>', "the values that are not in cells (c:numLit, c:strLit)"],
      ["<c:chart>", '<c:clrMapOvr bg1="dk1" tx1="lt1"/><c:chart>', "the colors in place of those of the theme (c:clrMapOvr)"],
      [SERIES_END, extension("<c15:datalabelsRange><c15:f>Data!$A$2:$A$3</c15:f></c15:datalabelsRange>") + SERIES_END, "the data labels from cells (c15:datalabelsRange)"],
      [LABELS, '<c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich><a:bodyPr/><a:p><a:fld id="{1}" type="VALUE"><a:t>q</a:t></a:fld></a:p></c:rich></c:tx><c:showVal val="1"/></c:dLbl>', "a field in a data label (a:fld)"],
      [LABELS, "<c:dLbls><c:dLbl><c:idx val=\"0\"/><c:layout><c:manualLayout><c:x val=\"0.1\"/></c:manualLayout></c:layout><c:showVal val=\"1\"/>#{extension('<c15:showLeaderLines val="1"/>')}</c:dLbl>", "the lines from the data labels to their points (c15:showLeaderLines)"],
      [LABELS_END, extension('<c15:spPr><a:prstGeom prst="wedgeRectCallout"/></c15:spPr>') + LABELS_END, "the shape of the data labels (c15:spPr)"],
      [LABELS_END, extension('<c15:layout><c:manualLayout><c:w val="0.2"/></c:manualLayout></c15:layout>') + LABELS_END, "the size of a data label (c15:layout)"],
      [%r{<c:dLbls>.*?</c:dLbls>(.*?</c:ser>)}, '\\1<c:dLbls><c:showVal val="1"/></c:dLbls>', "the data labels of a type (c:dLbls)"],
      [%r{<c:v>1</c:v>(.*)</c:chart></c:chartSpace>}, "<c:v>#N/A</c:v>\\1#{extension('<c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16>')}#{CHART_END}", "the gaps for #N/A (c16r3:dispNaAsBlank)"],
      ["</c:barChart>", "#{extension('<c15:filteredBarSeries><c15:ser><c:idx val="1"/></c15:ser></c15:filteredBarSeries>')}</c:barChart>", "the series or the categories that a filter hides (c15:filteredSeries)"],
      [SERIES_END, extension("<c14:invertSolidFillFmt><c14:spPr>#{RED.sub("FF0000", "00FF00")}</c14:spPr></c14:invertSolidFillFmt>") + SERIES_END, "the color of negative values (c14:invertSolidFillFmt)"],
      ["</c:chartSpace>", "#{extension('<c14:pivotOptions><c14:dropZoneFilter val="1"/></c14:pivotOptions>')}</c:chartSpace>", "the field buttons of the pivot chart (c14:pivotOptions)"],
      ["</c:valAx>", '<c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl><c:numFmt formatCode="0.0" sourceLinked="0"/></c:dispUnitsLbl></c:dispUnits></c:valAx>', "the text or the number format of the display unit (c:dispUnitsLbl)"],
      ["<c:chart>", '<c:date1904 val="1"/><c:chart>', "the dates from 1904 (c:date1904)"],
      [CATEGORIES, "<c:cat><c:multiLvlStrRef><c:f>Data!$A$2:$B$3</c:f></c:multiLvlStrRef></c:cat>", "the levels of the categories (c:multiLvlStrRef)"],
      [SERIES_LOOK, SERIES_LOOK.sub("</c:spPr>", "<a:sp3d><a:bevelT/></a:sp3d></c:spPr>"), "the depth (a:sp3d)"],
      [SERIES_LOOK, SERIES_LOOK.sub("</c:spPr>", "<a:ln w=\"9\">#{GRADIENT}</a:ln></c:spPr>"), "a gradient, a pattern, a picture, or a shade of a fill or a line"],
      [SERIES_LOOK, SERIES_LOOK.sub("</c:spPr>", "#{EFFECTS}</c:spPr>"), "an effect such as a shadow (a:effectLst)"],
      [SERIES_LOOK, SERIES_LOOK.sub("</c:spPr>", '<a:ln w="12700" cmpd="dbl"/></c:spPr>'), "the dashes, the compound type, or the ends of a line (a:ln)"],
      [AXIS_END, text(' strike="sngStrike" cap="all"/>') + AXIS_END, "a font, a case, a spacing, or a line of the text"],
      [AXIS_END, text("/>", ' vert="wordArtVert"') + AXIS_END, "the direction or the columns of the text (a:bodyPr)"]
    ],
    pivot_table: [
      [PIVOT_END, "<formats count=\"1\"><format dxfId=\"0\"><pivotArea/></format></formats>#{PIVOT_END}", "the formats of its cells (formats)"],
      [PIVOT_END, "<chartFormats count=\"1\"><chartFormat chart=\"0\" format=\"0\"><pivotArea/></chartFormat></chartFormats>#{PIVOT_END}", "the formats of its charts (chartFormats)"],
      [PIVOT_END, "<conditionalFormats count=\"1\"><conditionalFormat priority=\"1\"><pivotAreas/></conditionalFormat></conditionalFormats>#{PIVOT_END}", "the conditional formats (conditionalFormats)"],
      [PIVOT_END, "<filters count=\"1\"><filter fld=\"0\" type=\"captionEqual\" id=\"1\"><autoFilter ref=\"A1\"/></filter></filters>#{PIVOT_END}", "the filters of its labels or values (filters)"],
      [PIVOT_END, "<extLst><ext uri=\"{1}\"><x14:pivotTableDefinition hideValuesRow=\"1\"/></ext></extLst>#{PIVOT_END}", "the settings of Excel 2010 (x14:pivotTableDefinition)"],
      ['name="PivotTable1"', 'name="PivotTable1" gridDropZones="1"', "the classic layout (gridDropZones)"],
      ['name="PivotTable1"', 'name="PivotTable1" rowHeaderCaption="Row"', "a setting of its display (pivotTableDefinition)"],
      ['axis="axisRow"', 'axis="axisRow" dragToRow="0"', "a setting of a field (pivotField)"],
      ['<item t="default"/>', '<item x="0" h="1"/><item t="default"/>', "a hidden, a collapsed, or a renamed item (item)"],
      ["</cacheFields>", '</cacheFields><calculatedItems count="1"><calculatedItem formula="a+b"><pivotArea/></calculatedItem></calculatedItems>', "the calculated items (calculatedItem)", CACHE],
      ["<sharedItems/></cacheField>", '<sharedItems/><fieldGroup base="0"/></cacheField>', "the groups of a field (fieldGroup)", CACHE]
    ]
  }.freeze
  # What is lost without a name, with the reason. A path is of up to five elements.
  NOT_NAMED = {
    "ids, languages, and counters that the program gives anew" =>
      %r{(?:/extLst(?:/ext(?:@uri=.*)?)?|/(?:creationId|uniqueId|useLocalDpi|xForSave|lang)(?:@.*)?|@(?:xmlns(?::\w+)?|mc:Ignorable|xr:uid|id|r:id|r:embed|r:link|cacheId|lang|altLang|kumimoji|macro|textlink|cstate)=.*|/cNvPr@name=.*)\z},
    "a relation between an axis and a type of the plot, which is numbered anew" => %r{/(?:axId|crossAx)(?:@val=\d+)?\z},
    "an element or an attribute that says what holds without it" =>
      %r{(?:/lstStyle|/prstDash|/effectLst|/(?:sp|pic)Locks|/avLst|/fillRect|/endParaRPr(?:@.*)?|/bandFmts|/thickness(?:@val=0)?|/pPr@rtl=0|serAx/crosses(?:@val=autoZero)?|/date1904(?:@val=0)?|/dLbls(?:/show\w+(?:@val=0)?)?|/dispNaAsBlank(?:@val=1)?|/dataDisplayOptions16|@(?:u=none|strike=noStrike|baseline=0|i=0|kern=\d+|cmpd=sng|sourceLinked=0|rot=(?:0|-60000000)|vert=horz|wrap=square|rtlCol=0|algn=ctr)|/(?:bodyPr|rPr|pPr|defRPr|ln|xfrm|spPr|txPr|txPr/p)(?:@(?:anchor|anchorCtr|spcFirstLastPara|vertOverflow|horzOverflow)=\w+)?)\z},
    "a font of the theme, which a text has without it" => %r{/defRPr/(?:latin|ea|cs)(?:@typeface=\+m[nj]-\w+)?\z},
    "the text of a shape that has none" => %r{/sp/txBody(?:/p(?:/pPr@algn=l)?)?\z},
    "what goes with the data labels from cells" => %r{(?:/fld(?:@type=CELLRANGE|/.*)?|/showDataLabelsRange(?:@val=1)?|/dlblFieldTable)\z},
    "the join and the cap of a line, which show only where it is thick" => %r{/ln(?:/round|@cap=\w+)\z},
    "the box of a drawing in units, which follows from its cells" => %r{/xfrm/(?:off|ext)(?:@(?:x|y|cx|cy)=-?\d+)?\z},
    "a copy of the values of cells, which the program reads anew" => %r{/(?:str|num|dlblRange)Cache(?:/.*)?\z},
    "the kind of the cells that the horizontal values are in" => %r{/xVal/strRef(?:/f)?\z},
    "the leader lines of a pie chart, which its labels hold" => %r{/showLeaderLines(?:@val=[01])?\z},
    "the style of the chart in the form for Excel 2007, which c:style holds" => %r{/AlternateContent(?:/.*|@.*)?\z},
    "the layout of the result, which the program makes anew when it refreshes the pivot table" =>
      %r{(?:/(?:row|col)Items(?:/.*|@.*)?|@refreshedDate=.*|@maxDate=.*|/(?:cacheVersionInfo|dataSourceClean|pivotCacheDefinition|pivotTableDefinition16)(?:/.*|@.*)?)\z}
  }.freeze
  CHANGES = { shape: { rotation: 9 }, image: { rotation: 9 }, chart: { gap_width: 9 }, pivot_table: { name: "z" } }.freeze
  PART_OF = { shape: DRAWING, image: DRAWING, chart: CHART, pivot_table: PIVOT }.freeze

  def self.bytes
    @bytes ||= Xlsxrb.write(Xlsxrb.build do |b|
      b.sheet("Data") do |s|
        [%w[k v], ["a", 1], ["b", 2]].each { |cells| s.row(cells) }
        line = { color: "FF0000", width: 1 }
        s.shape(preset: :rect, text: "Hi", from_column: 4, from_row: 1, to_column: 5, to_row: 3, line: line)
        s.image(PNG, filename: "a.png", from_column: 6, from_row: 1, line: line)
        s.chart(type: :column, title: "T", from_column: 8, from_row: 1, to_column: 12, to_row: 9, data_labels: { show_value: true },
                series: [{ categories: "Data!$A$2:$A$3", values: "Data!$B$2:$B$3", fill: { color: "FF0000" } }])
        s.pivot_table("A1:B3", row_fields: ["k"], data_fields: [{ field: "v", subtotal: :sum }], destination: "K1")
      end
    end)
  end

  # Returns the loaded +kind+ of a file that has +text+ at +place+ of +part+.
  def object(kind, place, text, part = PART_OF.fetch(kind))
    entries = Xlsxrb::Ooxml::ZipReader.open(self.class.bytes) { |zip| zip.entry_names.to_h { |name| [name, zip.read_entry(name)] } }
    changed = entries.fetch(part).sub(place, text)
    assert_not_equal entries.fetch(part), changed, "nothing is at #{place.inspect}"
    entries[part] = changed.sub(/<(?:xdr:wsDr|c:chartSpace|pivotTableDefinition) /) { |tag| "#{tag}#{MORE_NAMESPACES} " }
    entries[LINKS] = entries[LINKS].sub("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" ' \
                                                            'Target="https://example.com/" TargetMode="External"/></Relationships>')
    out = StringIO.new(+"".b)
    Xlsxrb::Ooxml::ZipWriter.open(out) { |zip| entries.each { |name, data| zip.add_binary_entry(name, data) } }
    Xlsxrb.load(StringIO.new(out.string))["Data"].public_send(:"#{kind}s").first
  end

  def names(object, **changes)
    Xlsxrb::Ooxml::LostFormats.names(object, object.with(discard_unsupported: true, **changes))
  end

  LOST.each do |kind, cases|
    cases.each do |place, text, name, part|
      test "#{kind} loses #{name}: #{text[0, 60]}" do
        object = object(kind, place, text, part || PART_OF.fetch(kind))
        assert_equal [name], names(object, **CHANGES.fetch(kind))
      end
    end
  end

  test "every format of the tables is looked for in a file" do
    formats = { shape: :DRAWING, image: :DRAWING, chart: :CHART, pivot_table: :PIVOT }.flat_map { |kind, table| Xlsxrb::Ooxml::LostFormats.const_get(table).map { |format| [kind, format.name] } }
    seen = LOST.flat_map { |kind, cases| cases.map { |_, _, name, _| [kind, name] } }
    drawings = %i[shape image]
    missing = formats.reject { |kind, name| seen.any? { |k, n| n == name && (k == kind || (drawings.include?(k) && drawings.include?(kind))) } }
    assert_empty missing
  end

  # Yields each loaded object of the fixtures that has a source, with its source, what the writer makes of it, and its table.
  def each_sample
    lost = Xlsxrb::Ooxml::LostFormats
    writer = Xlsxrb::Ooxml::Writer.new
    Dir[File.expand_path("../../fixtures/{excel,reader_generated}/*.xlsx", __dir__)].each do |path|
      next if Xlsxrb::Ooxml::ZipReader.open(path) { |zip| zip.entry_names.grep(/drawing\d*\.xml\z|pivotTable/) }.empty?

      Xlsxrb.load(path).sheets.flat_map { |sheet| [*sheet.shapes, *sheet.images, *sheet.charts, *sheet.pivot_tables] }.each do |object|
        kept = Xlsxrb::Ooxml::KeptParts.of(object) or next
        source, written, table =
          case object
          when Xlsxrb::Elements::Chart then [kept.part&.xml, writer.send(:generate_chart_xml, object), :CHART]
          when Xlsxrb::Elements::PivotTable then [kept.xml + kept.cache.xml, lost.send(:pivot_xml, writer, object), :PIVOT]
          else [(kept.anchor.source_xml if kept.anchor&.object_count == 1), lost.send(:drawing_xml, writer, object), :DRAWING]
          end
        yield File.basename(path), source, written, lost.const_get(table) if source
      end
    end
  end

  # Returns how often each path is in +xml+: that of an element from the root, and that of an attribute.
  def paths(xml)
    counts = Hash.new(0)
    names = []
    Xlsxrb::Ooxml::KeptParts::Markup.each_tag(xml.b.freeze) do |tag|
      next names.pop if tag.kind == :close

      path = [*names, tag.name].join("/")
      counts[path] += 1
      tag.attributes.each { |key, value, _| counts["#{path}@#{key}=#{value}"] += 1 }
      names << tag.name if tag.kind == :open
    end
    counts
  end

  # Whether a table names what is at +path+, or what it is in.
  def named?(path, formats)
    elements = path[/\A[^@]*/].split("/")
    places = [elements.last(5).join("/") + path[/@.*/m].to_s, *(1..elements.size).map { |size| elements.first(size).last(5).join("/") }]
    places.any? { |place| formats.any? { |format| place.match?(format.pattern) } }
  end

  test "every loss in the fixtures has a name or a reason for having none" do
    samples = 0
    unknown = Hash.new { |hash, key| hash[key] = [] }
    each_sample do |file, source, written, formats|
      samples += 1
      held = paths(written)
      paths(source).each do |path, count|
        next if count <= held.fetch(path, 0) || NOT_NAMED.each_value.any? { |pattern| path.match?(pattern) }

        unknown[path] << file unless named?(path, formats)
      end
    end
    assert_operator samples, :>, 60
    assert_empty unknown.transform_values(&:uniq)
  end

  test "with raises, names each format, and returns no object, unless discard_unsupported: true is given" do
    place, text, name = LOST.fetch(:shape).first
    shape = object(:shape, place, text)
    error = assert_raise(ArgumentError) { shape.with(rotation: 9) }
    assert_equal "Elements::Shape#with loses what the file has for the shape and the class does not hold: #{name}. Give discard_unsupported: true if this may be lost", error.message
    both = shape.with(discard_unsupported: true, rotation: 9)
    assert_equal 9, both.rotation
    assert_equal 10, both.with(rotation: 10).rotation, "the formats are gone already"

    { image: "image", chart: "chart", pivot_table: "pivot table" }.each do |kind, words|
      place, text, name, part = LOST.fetch(kind).first
      loaded = object(kind, place, text, part || PART_OF.fetch(kind))
      error = assert_raise(ArgumentError) { loaded.with(**CHANGES.fetch(kind)) }
      assert_include error.message, "#with loses what the file has for the #{words} and the class does not hold: #{name}."
    end
  end

  test "with takes a change that loses nothing" do
    moved = object(:image, 'name=""/>', 'name=""><a:hlinkClick r:id="rId9"/></xdr:cNvPr>')
    assert_equal([3, 8], moved.with(from_column: 3, to_column: 8).then { |image| [image.from_column, image.to_column] })
    assert_equal moved, moved.with(rotation: moved.rotation)
    chart = object(:chart, "</c:chartSpace>", "#{self.class.extension('<c14:pivotOptions><c14:dropZoneFilter val="1"/></c14:pivotOptions>')}</c:chartSpace>")
    assert_equal(["Frame", 3], chart.with(name: "Frame", from_row: 3).then { |other| [other.name, other.from_row] })
    assert_raise(ArgumentError) { chart.with(gap_width: 9) }
    assert_equal 9, Xlsxrb::Elements::Shape.new(preset: :rect, from_column: 1, from_row: 1).with(rotation: 9).rotation
  end

  test "the file that a picture is linked to is written again and is not lost" do
    assert_empty names(object(:image, PICTURE, PICTURE.sub("/>", ' r:link="rId9"/>')), rotation: 9)
  end

  test "a format that the change replaces is not lost" do
    chart = object(:chart, %r{<c:tx>.*?</c:tx>}, "<c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx>")
    assert_empty names(chart, title: "Another")
    absolute = object(*LOST.fetch(:image).first.first(2).unshift(:image))
    assert_empty names(absolute, from_column: 2, from_row: 2, to_column: 4, to_row: 4, rotation: 9)
  end

  test "a format that has no effect in the file is not named" do
    blank = '<c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16>'
    assert_empty names(object(:chart, CHART_END, self.class.extension(blank) + CHART_END), gap_width: 9)
    lines = self.class.extension('<c15:showLeaderLines val="1"/>')
    assert_empty names(object(:chart, LABELS_END, lines + LABELS_END), gap_width: 9)
    assert_empty names(object(:chart, "</c:barChart>", '<c:dLbls><c:showVal val="1"/></c:dLbls></c:barChart>'), gap_width: 9)
  end

  test "a member of a group that keeps its other members names only the group" do
    member = object(:image, %r{(<xdr:pic>)(.*?</xdr:pic>)}, '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>\1\2\1\2</xdr:grpSp>')
    assert_equal ["the group (xdr:grpSp)"], names(member, rotation: 9)
  end

  test "what Excel saves of a chart that it made is not lost" do
    charts = %w[drawings chart_types].flat_map { |name| Xlsxrb.load(File.expand_path("../../fixtures/excel/#{name}.xlsx", __dir__)).sheets.flat_map(&:charts) }
    assert_operator charts.size, :>=, 20
    charts.each { |chart| assert_not_equal chart, chart.with(rounded_corners: !chart.rounded_corners?) }
    pivot_tables = Xlsxrb.load(File.expand_path("../../fixtures/excel/pivot_table.xlsx", __dir__)).sheets.flat_map(&:pivot_tables)
    assert_equal 1, pivot_tables.size
    assert_equal "Another", pivot_tables.first.with(name: "Another").name
  end

  test "discard_unsupported takes true or false, and only where a format can be lost" do
    omit "Passes values the signatures do not allow, which RBS runtime checks reject first" if defined?(RBS::Test)

    LOST.each_key do |kind|
      object = object(kind, LOST.fetch(kind).last[0], LOST.fetch(kind).last[1], LOST.fetch(kind).last[3] || PART_OF.fetch(kind))
      [nil, "true", 1].each { |value| assert_raise(ArgumentError) { object.with(discard_unsupported: value, **CHANGES.fetch(kind)) } }
      assert_same object, object.with(discard_unsupported: true)
    end
    assert_raise(ArgumentError) { Xlsxrb::Elements::Cell.new(row_index: 0, column_index: 0, value: 1).with(discard_unsupported: true) }
  end

  test "the texts that a format depends on are found in time that grows with the size of the part" do
    ["<a><b/></a>", "<c:ser><c:dLbls>", "<c:ser>", "<ser></ser", "<c:ser", "a:b"].each do |text|
      xml = "<c:chartSpace>#{text * 5_000}"
      seconds = Array.new(3) do
        start = Process.clock_gettime(Process::CLOCK_MONOTONIC)
        Xlsxrb::Ooxml::LostFormats.const_get(:CHART).each { |format| xml.match?(format.only) if format.only }
        Process.clock_gettime(Process::CLOCK_MONOTONIC) - start
      end.min
      assert_operator seconds, :<, 0.1, text
    end
  end
end
