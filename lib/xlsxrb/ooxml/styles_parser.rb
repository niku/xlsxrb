# frozen_string_literal: true

# rbs_inline: enabled

require_relative "xml_parser"
require_relative "../elements/styles"

module Xlsxrb
  module Ooxml
    # SAX-based parser for xl/styles.xml.
    # Returns an Elements::Styles with :number_formats, :fonts, :fills, :borders, :cell_formats, :cell_style_formats,
    # :cell_styles, and :differential_formats, and with :table_styles, :indexed_colors, and :recent_colors when the file has them.
    class StylesParser
      #: (String? xml_string) -> Elements::Styles
      def self.parse(xml_string)
        return Elements::Styles.new if xml_string.nil? || xml_string.empty?

        styles = Elements::Styles.new((scan_plain(xml_string) || parse_xml(xml_string)).result)
        # Resolves the number format of every cell format now, so that it is not done while rows are read.
        styles.format_type(0)
        styles
      end

      #: (String xml_string) -> Listener
      def self.parse_xml(xml_string)
        listener = Listener.new
        XmlParser.parse(xml_string, listener)
        listener
      end
      private_class_method :parse_xml

      PLAIN_DECLARATION_RE = /\A<\?xml version="1\.0"(?: encoding="(?i:utf-8)")?(?: standalone="(?:yes|no)")?\?>/
      PLAIN_NAME = /[A-Za-z_][A-Za-z0-9_.-]*/
      PLAIN_ATTRIBUTE = /\s+(?:#{PLAIN_NAME}:)?#{PLAIN_NAME}="(?:[^"<&\x00-\x1F]|&(?:amp|lt|gt|quot|apos);)*"/
      PLAIN_TAG_RE = %r{\G\s*<(/)?(?:(#{PLAIN_NAME}):)?(#{PLAIN_NAME})((?:#{PLAIN_ATTRIBUTE})*)\s*(/)?>}
      PLAIN_ATTRIBUTE_RE = /([^\s=]+)="([^"]*)"/
      private_constant :PLAIN_DECLARATION_RE, :PLAIN_NAME, :PLAIN_ATTRIBUTE, :PLAIN_TAG_RE, :PLAIN_ATTRIBUTE_RE

      # Reads a stylesheet that has only elements and attributes, as Excel and this library write
      # it, in about a third of the time that REXML takes. The stylesheet is read once for every
      # workbook that is built or loaded, and is most of the work for a small one.
      # Returns nil for a document with anything else in it (text, comments, a document type), and
      # for one that is not well-formed, so that XmlParser reads it or reports what is wrong.
      #: (String xml_string) -> Listener?
      def self.scan_plain(xml_string)
        # The stylesheet of a workbook that is built is US-ASCII when the locale is not a UTF-8 one.
        xml_string = xml_string.dup.force_encoding(Encoding::UTF_8) if xml_string.encoding == Encoding::US_ASCII
        return nil unless xml_string.encoding == Encoding::UTF_8 && xml_string.valid_encoding?

        listener = Listener.new
        open_tags = [] #: Array[String]
        prefixes = { "xml" => true, "xmlns" => true } #: Hash[String, bool]
        pos = xml_string[PLAIN_DECLARATION_RE]&.bytesize || 0
        while (tag = xml_string.byteindex(PLAIN_TAG_RE, pos) && Regexp.last_match)
          pos = tag.byteend(0)
          closing, prefix, name, attributes, empty = tag.captures
          qname = prefix ? "#{prefix}:#{name}" : name
          if closing
            return nil unless attributes.empty? && !empty && open_tags.pop == qname
          else
            attrs = {} #: Hash[String, String]
            attributes.scan(PLAIN_ATTRIBUTE_RE) do |key, value|
              return nil if attrs.key?(key)

              prefixes[key.delete_prefix("xmlns:")] = true if key.start_with?("xmlns:")
              attrs[key] = value.include?("&") ? REXML::Text.unnormalize(value) : value
            end
            used_prefixes = [prefix, *attrs.each_key.filter_map { |key| key[/\A[^:]+(?=:)/] }].compact
            return nil unless used_prefixes.all? { |used| prefixes.key?(used) } && open_tags.size < XmlParser::MAX_ELEMENT_DEPTH

            listener.start_element(nil, name, qname, attrs)
            open_tags << qname unless empty
          end
          listener.end_element(nil, name, qname) if closing || empty
          break if open_tags.empty?
        end
        listener if open_tags.empty? && pos.positive? && xml_string.byteindex(/\G\s*\z/, pos)
      end
      private_class_method :scan_plain

      # SAX listener for parsing styles.xml content.
      class Listener
        include REXML::SAX2Listener

        attr_reader :result

        def initialize
          @result = {
            number_formats: {},
            fonts: [],
            fills: [],
            borders: [],
            cell_formats: [],
            cell_style_formats: [],
            cell_styles: [],
            differential_formats: []
          }
          @context = []
          @current_font = nil
          @current_fill = nil
          @current_fill_pattern = nil
          @current_gradient_stop = nil
          @current_border = nil
          @current_border_side = nil
          @current_xf = nil
          @in_cell_xfs = false
          @in_cell_style_xfs = false
          @current_dxf = nil
        end

        def start_element(_uri, localname, _qname, attrs)
          @context.push(localname)
          case localname
          when "numFmt"
            id = attrs["numFmtId"]&.to_i
            code = attrs["formatCode"]
            if @current_dxf
              @current_dxf[:number_format] = { number_format_id: id, format_code: code } if id && code
            elsif parent_context?("numFmts") && id && code
              @result[:number_formats][id] = code
            end
          when "dxf"
            @current_dxf = {} if parent_context?("dxfs")
          when "font"
            @current_font = {} if parent_context?("fonts") || (@current_dxf && parent_context?("dxf"))
          when "b"
            @current_font[:bold] = truthy_val?(attrs) if @current_font
          when "i"
            @current_font[:italic] = truthy_val?(attrs) if @current_font
          when "strike"
            @current_font[:strike] = truthy_val?(attrs) if @current_font
          when "shadow"
            @current_font[:shadow] = truthy_val?(attrs) if @current_font
          when "outline"
            @current_font[:outline] = truthy_val?(attrs) if @current_font
          when "condense"
            @current_font[:condense] = truthy_val?(attrs) if @current_font
          when "extend"
            @current_font[:extend] = truthy_val?(attrs) if @current_font
          when "u"
            @current_font[:underline] = attrs["val"] || "single" if @current_font
          when "vertAlign"
            @current_font[:vertical_align] = attrs["val"] if @current_font && attrs["val"]
          when "sz"
            if @current_font
              sz_val = attrs["val"]&.to_f
              @current_font[:size] = sz_val
            end
          when "color"
            parent_context?("mruColors") ? (@result[:recent_colors] ||= []) << extract_color(attrs).to_h : handle_color(attrs)
          when "rgbColor"
            (@result[:indexed_colors] ||= []) << attrs["rgb"] if parent_context?("indexedColors") && attrs["rgb"]
          when "tableStyles", "tableStyle", "tableStyleElement"
            handle_table_style(localname, attrs)
          when "name"
            @current_font[:name] = attrs["val"] if @current_font
          when "family"
            @current_font[:family] = attrs["val"].to_i if @current_font && attrs["val"]
          when "charset"
            @current_font[:charset] = attrs["val"].to_i if @current_font && attrs["val"]
          when "scheme"
            @current_font[:scheme] = attrs["val"] if @current_font && attrs["val"]
          when "fill"
            @current_fill = {} if parent_context?("fills") || (@current_dxf && parent_context?("dxf"))
          when "patternFill"
            # A cell shows no fill for a pattern without a type, and a differential format a solid one.
            @current_fill_pattern = attrs["patternType"] || ("none" unless @current_dxf) if @current_fill
          when "gradientFill"
            if @current_fill
              gradient = { type: Elements::Enums.from_xml(:gradient_type, attrs["type"]), degree: attrs["degree"]&.to_f }
              %w[left right top bottom].each { |side| gradient[side.to_sym] = attrs[side].to_f if attrs[side] }
              @current_fill[:gradient] = gradient.compact.merge(stops: [])
            end
          when "stop"
            @current_gradient_stop = { position: attrs["position"].to_f } if @current_fill&.dig(:gradient)
          when "fgColor", "bgColor"
            handle_fill_color(localname, attrs) if @current_fill
          when "border"
            if parent_context?("borders") || (@current_dxf && parent_context?("dxf"))
              @current_border = {}
              @current_border[:diagonal_up] = true if boolean_val(attrs["diagonalUp"])
              @current_border[:diagonal_down] = true if boolean_val(attrs["diagonalDown"])
              ol = attrs["outline"]
              @current_border[:outline] = boolean_val(ol) unless ol.nil?
            end
          when "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"
            handle_border_side(localname, attrs)
          when "cellXfs"
            @in_cell_xfs = true
          when "cellStyleXfs"
            @in_cell_style_xfs = true
          when "cellStyle"
            entry = { name: attrs["name"], cell_style_format_id: attrs["xfId"]&.to_i, builtin_id: attrs["builtinId"]&.to_i }
            entry[:outline_level] = attrs["iLevel"].to_i if attrs["iLevel"]
            entry[:hidden] = true if boolean_val(attrs["hidden"])
            entry[:custom_builtin] = true if boolean_val(attrs["customBuiltin"])
            @result[:cell_styles] << entry.compact
          when "xf"
            handle_xf(attrs)
          when "alignment"
            handle_alignment(attrs)
          when "protection"
            handle_protection(attrs)
          end
        end

        def end_element(_uri, localname, _qname)
          case localname
          when "font"
            if @current_font
              if @current_dxf
                @current_dxf[:font] = @current_font
              else
                @result[:fonts] << @current_font
              end
              @current_font = nil
            end
          when "stop"
            if @current_gradient_stop
              @current_fill[:gradient][:stops] << @current_gradient_stop if @current_fill&.dig(:gradient)
              @current_gradient_stop = nil
            end
          when "fill"
            if @current_fill
              @current_fill[:pattern_type] = @current_fill_pattern if @current_fill_pattern
              if @current_dxf
                @current_dxf[:fill] = @current_fill
              else
                @result[:fills] << @current_fill
              end
              @current_fill = nil
              @current_fill_pattern = nil
            end
          when "dxf"
            if @current_dxf
              (@result[:differential_formats] ||= []) << @current_dxf
              @current_dxf = nil
            end
          when "border"
            if @current_border
              if @current_dxf
                @current_dxf[:border] = @current_border
              else
                @result[:borders] << @current_border
              end
              @current_border = nil
            end
          when "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"
            @current_border_side = nil
          when "cellXfs"
            @in_cell_xfs = false
          when "cellStyleXfs"
            @in_cell_style_xfs = false
          when "xf"
            finalize_xf
          end
          @context.pop
        end

        def characters(_text)
          # No text content needed for styles
        end

        private

        def parent_context?(tag)
          @context.length >= 2 && @context[-2] == tag
        end

        def handle_color(attrs)
          if @current_gradient_stop
            color = extract_color(attrs)
            @current_gradient_stop[:color] = color unless color.empty?
          elsif @current_font
            color = extract_color(attrs)
            @current_font[:color] = color unless color.empty?
          elsif @current_border && @current_border_side
            color = extract_color(attrs)
            unless color.empty?
              @current_border[@current_border_side] ||= {}
              @current_border[@current_border_side][:color] = color
            end
          end
        end

        def handle_fill_color(localname, attrs)
          color = extract_color(attrs)
          return if color.empty?

          key = localname == "fgColor" ? :foreground_color : :background_color
          @current_fill[key] = color
        end

        def handle_border_side(side, attrs)
          return unless @current_border

          @current_border_side = side.to_sym
          style = attrs["style"]
          @current_border[@current_border_side] = { style: style } if style
        end

        def handle_xf(attrs)
          @current_xf = {
            number_format_id: attrs["numFmtId"]&.to_i,
            font_id: attrs["fontId"]&.to_i,
            fill_id: attrs["fillId"]&.to_i,
            border_id: attrs["borderId"]&.to_i,
            cell_style_format_id: attrs["xfId"]&.to_i,
            apply_number_format: apply_flag(attrs["applyNumberFormat"]),
            apply_font: apply_flag(attrs["applyFont"]),
            apply_fill: apply_flag(attrs["applyFill"]),
            apply_border: apply_flag(attrs["applyBorder"]),
            apply_alignment: apply_flag(attrs["applyAlignment"]),
            apply_protection: apply_flag(attrs["applyProtection"])
          }
          @current_xf[:quote_prefix] = true if boolean_val(attrs["quotePrefix"])
          @current_xf[:pivot_button] = true if boolean_val(attrs["pivotButton"])
        end

        # Reads the names of the default styles of tables, and the styles that the file defines.
        #: (String localname, Hash[String, String] attrs) -> void
        def handle_table_style(localname, attrs)
          case localname
          when "tableStyles"
            @result[:table_styles] = { default_table_style: attrs["defaultTableStyle"], default_pivot_style: attrs["defaultPivotStyle"] }.compact
          when "tableStyle"
            table_styles = @result[:table_styles] || {} #: Hash[Symbol, untyped]
            styles = table_styles[:styles] ||= [] #: Array[untyped]
            styles.push({ name: attrs["name"], pivot: given_flag(attrs["pivot"]), table: given_flag(attrs["table"]), elements: [] }.compact)
          else
            style = @result.dig(:table_styles, :styles)&.last
            style[:elements] << { type: attrs["type"], size: attrs["size"]&.to_i, differential_format_id: attrs["dxfId"]&.to_i }.compact if style
          end
        end

        # Returns whether an xf applies a part of its format. A cell format that does not tell does not, and a cell
        # style format does, so it is nil there, as is one that is written without the flag.
        #: (String? val) -> bool?
        def apply_flag(val)
          given = given_flag(val)
          given.nil? && @in_cell_xfs ? false : given
        end

        # Returns nil for a flag that is not given.
        #: (String? val) -> bool?
        def given_flag(val)
          val && boolean_val(val)
        end

        #: (untyped val) -> bool
        def boolean_val(val)
          val == "1" || (val&.casecmp?("true") || false)
        end

        def truthy_val?(attrs)
          val = attrs["val"]
          val.nil? || (val != "0" && val.downcase != "false")
        end

        def handle_alignment(attrs)
          target = @current_xf || (@current_dxf if parent_context?("dxf"))
          return unless target

          alignment = {}
          alignment[:horizontal] = attrs["horizontal"] if attrs["horizontal"]
          alignment[:vertical] = attrs["vertical"] if attrs["vertical"]
          alignment[:wrap_text] = true if boolean_val(attrs["wrapText"])
          alignment[:text_rotation] = attrs["textRotation"]&.to_i if attrs["textRotation"]
          alignment[:indent] = attrs["indent"]&.to_i if attrs["indent"]
          alignment[:relative_indent] = attrs["relativeIndent"].to_i if attrs["relativeIndent"]
          alignment[:shrink_to_fit] = true if boolean_val(attrs["shrinkToFit"])
          alignment[:reading_order] = attrs["readingOrder"].to_i if attrs["readingOrder"]
          alignment[:justify_last_line] = true if boolean_val(attrs["justifyLastLine"])
          target[:alignment] = alignment unless alignment.empty?
        end

        def handle_protection(attrs)
          target = @current_xf || (@current_dxf if parent_context?("dxf"))
          return unless target

          protection = {}
          protection[:locked] = !%w[0 false].include?(attrs["locked"]&.downcase) unless attrs["locked"].nil?
          protection[:hidden] = boolean_val(attrs["hidden"]) unless attrs["hidden"].nil?
          target[:protection] = protection unless protection.empty?
        end

        def finalize_xf
          return unless @current_xf

          if @in_cell_xfs
            @result[:cell_formats] << @current_xf
          elsif @in_cell_style_xfs
            @result[:cell_style_formats] << @current_xf
          end
          @current_xf = nil
        end

        def extract_color(attrs)
          color = {}
          color[:auto] = true if %w[1 true].include?(attrs["auto"])
          color[:rgb] = attrs["rgb"] if attrs["rgb"]
          color[:theme] = attrs["theme"].to_i if attrs["theme"]
          color[:indexed] = attrs["indexed"].to_i if attrs["indexed"]
          color[:tint] = attrs["tint"].to_f if attrs["tint"]
          return color if color.empty?

          Elements::Color.new(**color)
        rescue ArgumentError
          {}
        end
      end
    end
  end
end
