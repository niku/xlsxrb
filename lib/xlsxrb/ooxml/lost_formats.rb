# frozen_string_literal: true

# rbs_inline: enabled

require_relative "kept_parts"

module Xlsxrb
  module Ooxml
    # Names what a loaded image, shape, chart, or pivot table loses when it is written from its attributes and
    # no longer as it was read: the formats of its source that its class does not hold (ADR 0065).
    #
    # The source is compared with what the writer makes of the same attributes, so a format that a class learns
    # to hold is no longer named without a change here. Only the formats of the tables below are named. What
    # changes neither the look nor the behavior, such as the ids that Excel gives to objects, is not in them:
    # test/xlsxrb/ooxml/lost_formats_test.rb lists it with the reason, and fails for a loss that is in neither.
    #
    # @api private
    module LostFormats
      # A format: how it is named to the caller, and what finds it. The pattern is matched with the end of the
      # path of an element, as "sp/spPr/ln", and of an attribute, as "sp/spPr/ln@w=9525". A format with +given+
      # is not lost by a change of one of these attributes, which replaces it. One with +only+ needs a text that
      # is found by it elsewhere in the source, without which the format has no effect.
      class Format
        attr_reader :name #: String
        attr_reader :pattern #: Regexp
        attr_reader :given #: Array[Symbol]
        attr_reader :only #: Regexp?

        #: (String name, Regexp pattern, ?given: Array[Symbol], ?only: Regexp?) -> void
        def initialize(name, pattern, given: [], only: nil)
          @name = name.freeze
          @pattern = pattern
          @given = given.freeze
          @only = only
          freeze
        end
      end

      # How many elements up a path goes.
      DEPTH = 5

      FRAME = [
        Format.new("the group (xdr:grpSp)", %r{(?:\A|/)grpSp\z}),
        Format.new("the position in the sheet instead of at a cell (xdr:absoluteAnchor)", /\AabsoluteAnchor\z/, given: KeptParts::PLACE_KEYS)
      ].freeze
      # What a picture, a shape, and the parts of a chart have in common.
      LOOK = [
        Format.new("an effect such as a shadow (a:effectLst)", %r{(?:effectLst/\w+|/effectDag)\z}),
        Format.new("a gradient, a pattern, a picture, or a shade of a fill or a line", %r{(?:(?:spPr|ln|rPr|defRPr)/(?:gradFill|pattFill|blipFill|grpFill)|(?:spPr|ln)/solidFill/\w+Clr/\w+)\z}),
        Format.new("the dashes, the compound type, or the ends of a line (a:ln)", %r{/ln(?:/prstDash@val=(?!solid)\w+|/custDash|@cmpd=(?!sng)\w+|/(?:head|tail)End@type=(?!none)\w+)\z}),
        Format.new("a font, a case, a spacing, or a line of the text", %r{(?:rPr|defRPr)(?:/(?:ea|cs)@typeface=(?!\+m[nj]-)[^@]++|/highlight|/ln|@strike=(?!noStrike)\w+|@u=(?!none)\w+|@baseline=(?!0\z)[-\d%]+|@cap=(?!none)\w+|@spc=(?!0\z)-?\d+)\z})
      ].freeze
      DRAWING = [
        *FRAME,
        Format.new("the theme style (xdr:style)", %r{/(?:sp|pic)/style\z}),
        Format.new("the link (a:hlinkClick)", %r{/(?:cNvPr|rPr)/hlink(?:Click|Hover)\z}),
        Format.new("the mirroring (flipH, flipV)", %r{/(?:sp|pic)/spPr/xfrm@flip[HV]=(?:1|true)\z}),
        Format.new("the depth (a:scene3d, a:sp3d)", %r{/(?:spPr|bodyPr)/(?:scene3d|sp3d|flatTx)\z}),
        Format.new("the shape that the picture is cut to (a:prstGeom)", %r{/pic/spPr/(?:custGeom|prstGeom@prst=(?!rect\z)\w+)\z}),
        Format.new("the recoloring, the tiles, or the background of the picture (a:blipFill)", %r{/pic/(?:blipFill/(?:tile|blip/(?!extLst|alphaModFix)\w+)|spPr/solidFill)\z}),
        Format.new("the vector graphic of the picture (asvg:svgBlip)", %r{/ext/svgBlip\z}),
        Format.new("the artistic effect of the picture (a14:imgProps)", %r{/ext/imgProps\z}),
        Format.new("the bullets, the indents, or the line spacing of the text (a:pPr)", %r{(?:/pPr(?:/(?:bu(?:Char|AutoNum|Blip)|lnSpc|spcBef|spcAft)|@(?:marL|indent|lvl)=(?!0\z)-?\d+)|txBody/lstStyle/\w+)\z}),
        Format.new("a field or a line break of the text (a:fld, a:br)", %r{txBody/p/(?:fld|br)\z}),
        Format.new("the locks (a:spLocks, a:picLocks)", %r{/(?:sp|pic)Locks@no\w+=(?:1|true)\z}),
        *LOOK
      ].freeze
      # A series that has no data labels of its own, for which those of its type stand.
      UNLABELED_SERIES = %r{<(?:[\w.-]++:)?ser>(?:(?!dLbls|</?(?:[\w.-]++:)?ser>).)*+</(?:[\w.-]++:)?ser>}m
      CHART = [
        Format.new("a series, an axis, or a type of the plot (c:plotArea)", %r{plotArea/(?:\w+Chart(?:/ser)?|\w+Ax(?:/delete@val=(?:0|false))?)\z}),
        Format.new("the cell that the title shows (c:strRef)", %r{\AchartSpace/chart/title/tx/strRef\z}, given: %i[title]),
        Format.new("the cell that the title of an axis shows (c:strRef)", %r{Ax/title/tx/strRef\z}),
        Format.new("the overlap of the title of an axis (c:overlay)", %r{Ax/title/overlay@val=(?:1|true)\z}),
        Format.new("the parts of a text that has several (a:p, a:r)", %r{title/tx/rich/p(?:/r)?\z}, given: %i[title]),
        Format.new("the font of a title or of a data label (a:defRPr, a:rPr)", %r{(?:\A|/)(?:rich/p/(?:pPr/defRPr|r/rPr)|txPr/p/pPr/defRPr)(?:/(?:solidFill|latin)|@(?:sz|b)=\w+|@i=(?:1|true))\z}),
        Format.new("the direction or the columns of the text (a:bodyPr)", %r{/bodyPr@(?:vert=(?!horz)\w+|numCol=(?!1\z)\d+)\z}),
        Format.new("the turn of a text (a:bodyPr)", %r{/bodyPr@rot=(?!0\z|-60000000\z)-?\d+\z}),
        Format.new("the values that are not in cells (c:numLit, c:strLit)", %r{/(?:num|str)Lit\z}),
        Format.new("the colors in place of those of the theme (c:clrMapOvr)", %r{chartSpace/clrMapOvr\z}),
        Format.new("the data labels from cells (c15:datalabelsRange)", %r{/datalabelsRange\z}),
        Format.new("a field in a data label (a:fld)", %r{/rich/p/fld@type=(?!CELLRANGE)\w+\z}),
        Format.new("the lines from the data labels to their points (c15:showLeaderLines)", %r{/extLst/ext/showLeaderLines@val=(?:1|true)\z}, only: /manualLayout/),
        Format.new("the shape of the data labels (c15:spPr)", %r{/ext/spPr/prstGeom@prst=(?!rect\z)\w+\z}),
        Format.new("the size of a data label (c15:layout)", %r{/ext/layout/manualLayout\z}),
        Format.new("the data labels of a type (c:dLbls)", %r{\w+Chart/dLbls/show(?:Val|CatName|SerName|Percent|LegendKey|BubbleSize)@val=(?:1|true)\z}, only: UNLABELED_SERIES),
        Format.new("the gaps for #N/A (c16r3:dispNaAsBlank)", %r{/dispNaAsBlank@val=(?:1|true)\z}, only: %r{>#N/A<}),
        Format.new("the series or the categories that a filter hides (c15:filteredSeries)", %r{/ext/(?:filtered\w+|fullRef|categoryFilterExceptions)\z}),
        Format.new("the color of negative values (c14:invertSolidFillFmt)", %r{/spPr/solidFill/\w+Clr@val=(?!FFFFFF)\w+\z}, only: /invertSolidFillFmt/),
        Format.new("the field buttons of the pivot chart (c14:pivotOptions)", %r{/pivotOptions/dropZone\w+@val=(?:1|true)\z}),
        Format.new("the text or the number format of the display unit (c:dispUnitsLbl)", %r{/dispUnitsLbl/(?:numFmt|tx)\z}),
        Format.new("the dates from 1904 (c:date1904)", %r{chartSpace/date1904@val=(?:1|true)\z}),
        Format.new("the levels of the categories (c:multiLvlStrRef)", %r{/multiLvlStrRef\z}),
        Format.new("the depth (a:sp3d)", %r{/spPr/sp3d/bevel[TB]\z}),
        *LOOK
      ].freeze
      PIVOT = [
        Format.new("the formats of its cells (formats)", %r{pivotTableDefinition/formats/format\z}),
        Format.new("the formats of its charts (chartFormats)", %r{pivotTableDefinition/chartFormats/chartFormat\z}),
        Format.new("the conditional formats (conditionalFormats)", %r{pivotTableDefinition/conditionalFormats/conditionalFormat\z}),
        Format.new("the filters of its labels or values (filters)", %r{pivotTableDefinition/filters/filter\z}),
        Format.new("the classic layout (gridDropZones)", /pivotTableDefinition@gridDropZones=(?:1|true)\z/),
        Format.new("a setting of its display (pivotTableDefinition)", /pivotTableDefinition@(?:(?:mergeItem|asteriskTotals|subtotalHiddenItems)=(?:1|true)|customListSort=(?:0|false)|(?:row|col)HeaderCaption=.+)\z/m),
        Format.new("a setting of a field (pivotField)", %r{pivotField(?:@(?:(?:multipleItemSelectionAllowed|insertPageBreak|autoShow|hideNewItems)=(?:1|true)|(?:dragTo\w+|showDropDowns)=(?:0|false)|subtotalCaption=.+)|/autoSortScope)\z}m),
        Format.new("a hidden, a collapsed, or a renamed item (item)", %r{pivotField/items/item@(?:h=(?:1|true)|sd=(?:0|false)|n=.+)\z}m),
        Format.new("the calculated items (calculatedItem)", /calculatedItem@formula=.*\z/m),
        Format.new("the groups of a field (fieldGroup)", %r{cacheField/fieldGroup\z}),
        Format.new("the settings of Excel 2010 (x14:pivotTableDefinition)", %r{/ext/(?:pivotTableDefinition@(?:hideValuesRow|fillDownLabelsDefault|visualTotalsForSets|calculatedMembersInFilters)|pivotField@(?:fillDownLabels|ignore)|dataField@pivotShowAs)=(?!0\z|false\z)\w+\z})
      ].freeze
      private_constant :DEPTH, :FRAME, :LOOK, :DRAWING, :UNLABELED_SERIES, :CHART, :PIVOT

      KINDS = { Image: "image", Shape: "shape", Chart: "chart", PivotTable: "pivot table" }.freeze
      private_constant :KINDS

      # Warns the caller of +with+ about the formats that are lost, unless they said that this is wanted.
      #: (untyped original, untyped changed, allowed: untyped) -> void
      def self.warn(original, changed, allowed:)
        type = original.class.name.to_s.split("::").last.to_s
        DslHelpers.reject_value("Elements::#{type}#with discard_unsupported:", "true or false", allowed) unless [true, false].include?(allowed)
        return if allowed

        lost = names(original, changed)
        return if lost.empty?

        Deprecation.warn("Elements::#{type}#with loses what the file has for the #{KINDS.fetch(type.to_sym)} and the class does not hold: " \
                         "#{lost.join(", ")}. Give discard_unsupported: true if this may be lost. Without it, version 0.5.0 will raise ArgumentError.", uplevel: nil)
      end

      # Returns the names of the formats that +original+, a loaded object, has in its file and +changed+, which
      # +with+ made of it, will not be written with.
      #: (untyped original, untyped changed) -> Array[String]
      def self.names(original, changed)
        source = KeptParts.of(original)
        return [] if source.nil? || changed.equal?(original)

        case original
        when Elements::PivotTable then lost(PIVOT, original, changed, source.xml + source.cache.xml) { |writer| pivot_xml(writer, original) }
        when Elements::Chart then chart(original, changed, source)
        else
          anchor = source.anchor
          return [] if anchor.nil? || KeptParts.of(changed).anchor

          # The rest of a group is of other objects as well, and is written from their attributes.
          formats = anchor.object_count == 1 ? DRAWING : FRAME
          lost(formats, original, changed, anchor.source_xml, moved: source.moved) { |writer| drawing_xml(writer, original) }
        end
      end

      class << self
        private

        #: (Elements::Chart original, Elements::Chart changed, KeptParts::ObjectSource source) -> Array[String]
        def chart(original, changed, source)
          kept = KeptParts.of(changed)
          anchor = source.anchor unless kept.anchor
          part = source.part unless kept.part
          names = anchor ? lost(FRAME, original, changed, anchor.source_xml) { "" } : [] #: Array[String]
          part ? names + lost(CHART, original, changed, part.xml) { |writer| writer.send(:generate_chart_xml, original) } : names
        end

        # Yields the writer that the text to compare with is made by, if the source has one of the formats.
        #: (Array[Format] formats, untyped original, untyped changed, String xml, ?moved: bool) { (Writer) -> String } -> Array[String]
        def lost(formats, original, changed, xml, moved: false)
          formats = formats.reject do |format|
            (moved && format.given.any?) || format.given.any? { |name| original.public_send(name) != changed.public_send(name) } || (format.only && !xml.match?(format.only))
          end
          read = found(formats, xml)
          return [] if read.empty?

          written = found(read.keys, yield(Writer.new))
          read.select { |format, texts| texts.any? { |text, count| count > written.dig(format, text).to_i } }.keys.map(&:name)
        end

        # Returns how often each format is in a part, by the text that its pattern finds.
        #: (Array[Format] formats, String xml) -> Hash[Format, Hash[String, Integer]]
        def found(formats, xml)
          any = Regexp.union(formats.map(&:pattern))
          counts = {} #: Hash[Format, Hash[String, Integer]]
          each_path(xml) do |path|
            next unless path.match?(any)

            formats.each do |format|
              text = path[format.pattern] or next
              held = counts[format] ||= Hash.new(0)
              held[text] += 1
            end
          end
          counts
        end

        # Yields the path of each element, and with it each attribute and its value.
        #: (String xml) { (String) -> void } -> void
        def each_path(xml)
          names = [] #: Array[String]
          KeptParts::Markup.each_tag(xml.b.freeze) do |tag|
            next names.pop if tag.kind == :close

            name = tag.name.dup.force_encoding(Encoding::UTF_8)
            path = [*names.last(DEPTH - 1), name].join("/")
            yield path
            tag.attributes.each { |key, value, _| yield "#{path}@#{key}=#{value}" }
            names << name if tag.kind == :open
          end
        end

        #: (Writer writer, Elements::Image | Elements::Shape drawing) -> String
        def drawing_xml(writer, drawing)
          XmlBuilder.build do |xml|
            if drawing.is_a?(Elements::Image)
              writer.send(:write_pic_anchor_xml, xml, { img: drawing.to_ooxml, id: 1, rid_index: 1 })
            else
              writer.send(:write_shape_anchor_xml, xml, { shape: drawing, id: 1 })
            end
          end
        end

        #: (Writer writer, Elements::PivotTable pivot_table) -> String
        def pivot_xml(writer, pivot_table)
          writer.send(:generate_pivot_table_xml, pivot_table, 1) + writer.send(:generate_pivot_cache_definition_xml, pivot_table)
        end
      end
    end
  end
end
