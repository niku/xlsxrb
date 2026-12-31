# frozen_string_literal: true

# rbs_inline: enabled

require_relative "xml_parser"
require_relative "xml_builder"
require_relative "shared_strings_parser"
require_relative "formula_names"
require_relative "formula_template"

module Xlsxrb
  module Ooxml
    # Streaming parser for xl/worksheets/sheetN.xml.
    # Uses a fast string-scanning approach for row/cell extraction,
    # falling back to REXML SAX only for column definitions and unmapped data.
    class WorksheetParser
      EMPTY_ARRAY = [].freeze
      EMPTY_HASH = {}.freeze
      EMPTY_BINARY = "".b.freeze
      TAG_DELIM_BYTES = [32, 62, 9, 10, 13, 47].freeze
      ROW_ATTR_START_BYTES = [104, 99, 111, 115].freeze

      # Parses all rows from a worksheet XML string.
      # Returns an Array of raw row hashes:
      #   { index:, cells: [{ ref:, type:, style_index:, value:, formula: }], attrs:, unmapped: }
      def self.parse(xml_string, shared_strings: [], styles: nil, date1904: false)
        return [] if xml_string.nil?

        rows = []
        each_row(xml_string, shared_strings: shared_strings, styles: styles, date1904: date1904) { |row| rows << row }
        rows
      end

      # Streaming parse: yields one raw row hash at a time.
      def self.each_row(xml_source, shared_strings: [], part_name: "xl/worksheets/sheet1.xml", styles: nil, date1904: false, trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, &block)
        return enum_for(:each_row, xml_source, shared_strings: shared_strings, part_name: part_name, styles: styles, date1904: date1904, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block
        return if xml_source.nil?
        raise ParseError, NO_WORKSHEET if xml_source.respond_to?(:empty?) && xml_source.empty?

        row_consumer = if trim_empty_rows
                         pending_empty = []
                         lambda do |row|
                           if row.empty?
                             pending_empty << row
                           else
                             pending_empty.each(&block)
                             pending_empty.clear
                             block.call(row)
                           end
                         end
                       else
                         block
                       end

        if pad_empty_rows
          current_expected_idx = 0
          inner_consumer = row_consumer
          row_consumer = lambda do |row|
            while current_expected_idx < row.index
              empty_row = StreamRow.fast_create(
                current_expected_idx, "".b, 0, 0, shared_strings, "", nil, false, false, nil, nil, styles, date1904, false, pad_empty_cells, nil
              )
              inner_consumer.call(empty_row)
              current_expected_idx += 1
            end
            inner_consumer.call(row)
            current_expected_idx = row.index + 1
          end
        end

        if xml_source.is_a?(String)
          fast_scan_rows_direct(xml_source, shared_strings, part_name, styles, date1904, pad_empty_cells, &row_consumer)
        else
          scan_rows_stream(xml_source, shared_strings, part_name, styles, date1904, pad_empty_cells, &row_consumer)
        end
      end

      # Parses column definitions (<cols>) from a worksheet.
      def self.parse_columns(xml_string, _part_name = "xl/worksheets/sheet1.xml")
        return [] if xml_string.nil? || xml_string.empty?
        return [] unless Utils.element?(xml_string, "cols")

        listener = ColumnsListener.new
        XmlParser.parse(xml_string, listener)
        listener.columns
      end

      # Yields Event objects for columns, rows, cells, and hyperlinks.
      def self.each_event(xml_string, shared_strings: [], part_name: "xl/worksheets/sheet1.xml", &block)
        return enum_for(:each_event, xml_string, shared_strings: shared_strings, part_name: part_name) unless block
        return if xml_string.nil? || xml_string.empty?

        # 1. Parse and yield column events
        if Utils.element?(xml_string, "cols")
          listener = ColumnsListener.new
          XmlParser.parse(xml_string, listener)
          listener.columns.each do |col|
            block.call(Event.new(
                         type: :column,
                         args: [col[:min], col[:max], col[:width], col[:hidden], col[:custom_width], col[:outline_level]],
                         source: { part: part_name }
                       ))
          end
        end

        # 2. Parse and yield row/cell events
        fast_scan_events(xml_string, shared_strings, part_name, &block)

        # 3. Parse and yield hyperlink events
        parse_hyperlinks(xml_string).each do |hl|
          block.call(Event.new(
                       type: :hyperlink,
                       args: [hl[:ref], hl[:rid], hl[:display], hl[:tooltip], hl[:location]],
                       source: { part: part_name, cell: hl[:ref] }
                     ))
        end
      end

      # Parses all hyperlink elements from worksheet XML.
      #
      # @param xml_string [String, nil]
      # @return [Array<Hash[Symbol, untyped]>]
      # @api private
      #: (String?) -> Array[Hash[Symbol, untyped]]
      def self.parse_hyperlinks(xml_string)
        return [] if xml_string.nil? || xml_string.empty?
        return [] unless xml_string.include?("hyperlinks")

        xml = PlainMarkup.of(xml_string).b
        section_start = xml.byteindex(HYPERLINKS_START)
        return [] unless section_start

        section_end = xml.byteindex(HYPERLINKS_END, section_start) || xml.bytesize
        links = []
        xml.byteslice(section_start, section_end - section_start).to_s.scan(HYPERLINK_TAG) do |hl_tag|
          ref = tag_attr(hl_tag, ' ref="')
          rid = tag_attr(hl_tag, ' r:id="') || tag_attr(hl_tag, ' id="') || hl_tag[/(?:[a-zA-Z0-9_.-]+:)?id="([^"]+)"/, 1]
          display = decoded_attr(hl_tag, ' display="')
          tooltip = decoded_attr(hl_tag, ' tooltip="')
          location = decoded_attr(hl_tag, ' location="')

          if ref
            entry = { ref: ref }
            entry[:rid] = rid if rid
            entry[:display] = display if display
            entry[:tooltip] = tooltip if tooltip
            entry[:location] = location if location
            links << entry
          end
        end
        links
      end

      # The start of a name with the prefix of a namespace, or without one.
      PREFIX = %r{(?:[^\s<>"'/=:]{1,255}:)?}n
      # The markup is found by whole tags, as an attribute may hold the same words.
      HYPERLINKS_START = %r{<#{PREFIX}hyperlinks(?=[\s/>])}n
      HYPERLINKS_END = %r{</#{PREFIX}hyperlinks\s*+>}n
      HYPERLINK_TAG = /<#{PREFIX}hyperlink\s[^<>"]*+(?:"[^"<]*+"[^<>"]*+)*+/n
      SHEET_DATA_START = %r{<(#{PREFIX})sheetData(?=[\s/>])}n
      SHEET_ROOT = %r{<#{PREFIX}(?:worksheet|chartsheet|dialogsheet|macrosheet)(?=[\s/>])}n
      private_constant :PREFIX, :HYPERLINKS_START, :HYPERLINKS_END, :HYPERLINK_TAG, :SHEET_DATA_START, :SHEET_ROOT

      # Returns the prefix of the element that holds the rows and where its start tag ends, or nil
      # for a sheet that has no rows.
      #: (String xml) -> [String, Integer]?
      def self.sheet_data_start(xml)
        found = xml.byteindex(SHEET_DATA_START)
        unless found
          raise ParseError, NO_WORKSHEET unless SHEET_ROOT.match?(xml)

          return nil
        end
        prefix = ::Regexp.last_match(1).to_s
        tag_end = xml.byteindex(">", found) or raise ParseError, NOT_CLOSED

        [prefix, tag_end] unless xml.getbyte(tag_end - 1) == 47 # <sheetData/>
      end
      private_class_method :sheet_data_start

      NOT_CLOSED = "Malformed XML: the rows of a sheet are not closed"
      NO_WORKSHEET = "Malformed XML: the part of a sheet has no worksheet"
      private_constant :NOT_CLOSED, :NO_WORKSHEET

      # ---- Fast string-scanning event parser (byte-level) ----
      #
      # SECURITY NOTE: This custom XML parsing approach is secure by design against
      # typical XML vulnerabilities:
      # - XXE (XML External Entity Expansion): It does not interpret DTDs or expand
      #   arbitrary entities. It purely scans for literal `<row>` and `<c>` tags.
      # - ReDoS: It uses O(1) byte indexing and bounded `String#index` searches
      #   rather than unbounded or backtracking regular expressions.

      def self.fast_scan_events(xml_src, shared_strings, part_name, &block)
        xml = PlainMarkup.of(xml_src).b # force ASCII-8BIT for O(1) byte indexing

        prefix, sd_open_end = sheet_data_start(xml)
        return unless prefix && sd_open_end

        sd_end_tag = "</#{prefix}sheetData>"
        sd_end = xml.index(sd_end_tag, sd_open_end)
        raise ParseError, NOT_CLOSED unless sd_end

        row_start_pattern = "<#{prefix}row"
        row_start_len = row_start_pattern.bytesize
        row_end_tag = "</#{prefix}row>"

        pos = sd_open_end + 1
        previous_end = 0
        last_row_index = -1
        shared_masters = {}

        while pos < sd_end
          row_start = xml.index(row_start_pattern, pos)
          break unless row_start && row_start < sd_end

          nb = xml.getbyte(row_start + row_start_len)
          unless TAG_DELIM_BYTES.include?(nb)
            pos = row_start + row_start_len
            next
          end
          raise ParseError, NOT_CLOSED if row_start < previous_end

          tag_end = xml.index(">", row_start + row_start_len)
          raise ParseError, NOT_CLOSED unless tag_end

          is_self_closing = xml.getbyte(tag_end - 1) == 47

          # Row index and attrs from tag substring (bounded search)
          row_tag = xml.byteslice(row_start, tag_end - row_start)
          r_val = tag_attr(row_tag, ' r="')
          row_index = r_val ? r_val.to_i - 1 : last_row_index + 1
          last_row_index = row_index

          attrs = extract_row_attrs(row_tag)

          row_source = { part: part_name, row: row_index }
          block.call(Event.new(
                       type: :row_start,
                       args: [row_index, attrs],
                       source: row_source
                     ))

          if is_self_closing
            block.call(Event.new(
                         type: :row_end,
                         args: [],
                         source: row_source
                       ))
            pos = tag_end + 1
            next
          end

          row_end = xml.index(row_end_tag, tag_end + 1)
          raise ParseError, NOT_CLOSED unless row_end && row_end < sd_end

          fast_scan_cells_events(xml, tag_end + 1, row_end, shared_strings, row_source, prefix, shared_masters, &block)

          block.call(Event.new(
                       type: :row_end,
                       args: [],
                       source: row_source
                     ))

          # The search for the next row goes through this one, to find a row that starts in it.
          pos = tag_end + 1
          previous_end = row_end
        end
      end

      private_class_method :fast_scan_events

      def self.extract_row_attrs(row_tag)
        attrs = EMPTY_HASH

        ht_val = tag_attr(row_tag, ' ht="')
        if ht_val
          attrs = {}
          attrs[:height] = ht_val.to_f
        end

        if row_tag.include?('hidden="1"') || row_tag.include?('hidden="true"')
          attrs = {} if attrs.equal?(EMPTY_HASH)
          attrs[:hidden] = true
        end

        if row_tag.include?('customHeight="1"') || row_tag.include?('customHeight="true"')
          attrs = {} if attrs.equal?(EMPTY_HASH)
          attrs[:custom_height] = true
        end

        if row_tag.include?('collapsed="1"') || row_tag.include?('collapsed="true"')
          attrs = {} if attrs.equal?(EMPTY_HASH)
          attrs[:collapsed] = true
        end

        ol_val = tag_attr(row_tag, ' outlineLevel="')
        if ol_val
          attrs = {} if attrs.equal?(EMPTY_HASH)
          attrs[:outline_level] = ol_val.to_i
        end

        s_val = tag_attr(row_tag, ' s="')
        if s_val
          attrs = {} if attrs.equal?(EMPTY_HASH)
          attrs[:style_index] = s_val.to_i
        end

        attrs
      end

      private_class_method :extract_row_attrs

      # Extract an attribute value from a small tag substring (bounded search).
      def self.tag_attr(tag, prefix)
        a_pos = tag.index(prefix)
        return nil unless a_pos

        val_start = a_pos + prefix.bytesize
        val_end = tag.index('"', val_start)
        return nil unless val_end

        tag.byteslice(val_start, val_end - val_start).force_encoding("UTF-8")
      end

      private_class_method :tag_attr

      # Like tag_attr, with entity references such as &amp; and &quot; decoded.
      def self.decoded_attr(tag, prefix)
        value = tag_attr(tag, prefix)
        value&.include?("&") ? REXML::Text.unnormalize(value) : value
      end

      private_class_method :decoded_attr

      def self.fast_scan_cells_events(xml, from, to, shared_strings, row_source, prefix = "", shared_masters = {}, &block)
        pos = from
        c_start_pattern = "<#{prefix}c"
        c_start_len = c_start_pattern.bytesize
        c_end_tag = "</#{prefix}c>"
        c_end_len = c_end_tag.bytesize

        v_tag_start_str = "<#{prefix}v>"
        v_tag_start_len = v_tag_start_str.bytesize
        v_tag_end_str = "</#{prefix}v>"
        v_tag_end_len = v_tag_end_str.bytesize

        is_tag_start_str = "<#{prefix}is"
        is_tag_start_len = is_tag_start_str.bytesize
        is_tag_end_str = "</#{prefix}is>"
        is_tag_end_len = is_tag_end_str.bytesize

        f_tag_start_str = "<#{prefix}f"
        f_tag_end_str = "</#{prefix}f>"
        f_tag_end_len = f_tag_end_str.bytesize

        while pos < to
          c_start = xml.index(c_start_pattern, pos)
          break unless c_start && c_start < to

          nb = xml.getbyte(c_start + c_start_len)
          unless TAG_DELIM_BYTES.include?(nb)
            pos = c_start + c_start_len
            next
          end

          c_tag_end = xml.index(">", c_start + c_start_len)
          break unless c_tag_end

          # Extract tag substring for bounded attribute search
          c_tag = xml.byteslice(c_start, c_tag_end - c_start)
          ref = tag_attr(c_tag, ' r="')
          type = tag_attr(c_tag, ' t="')
          style_str = tag_attr(c_tag, ' s="')
          style_index = style_str&.to_i

          # Self-closing <c ... />
          if xml.getbyte(c_tag_end - 1) == 47
            cell_source = row_source.dup
            cell_source[:cell] = ref
            block.call(Event.new(
                         type: :cell,
                         args: [ref, type, style_index, nil, nil],
                         source: cell_source
                       ))
            pos = c_tag_end + 1
            next
          end

          c_end = xml.index(c_end_tag, c_tag_end + 1)
          break unless c_end

          # Parse cell content sequentially (bounded to c_end - avoid unbounded scans)
          value = nil
          formula = nil
          inline_str = nil
          cpos = c_tag_end + 1
          while cpos < c_end
            tag_pos = xml.index("<", cpos)
            break unless tag_pos && tag_pos < c_end

            if xml.byteslice(tag_pos, v_tag_start_len) == v_tag_start_str
              v_val_start = tag_pos + v_tag_start_len
              v_end = xml.index(v_tag_end_str, v_val_start)
              if v_end
                raw_value = xml.byteslice(v_val_start, v_end - v_val_start)
                value = resolve_fast_value(raw_value, type, shared_strings)
                cpos = v_end + v_tag_end_len
              else
                cpos = tag_pos + v_tag_start_len
              end
            elsif xml.byteslice(tag_pos, f_tag_start_str.bytesize) == f_tag_start_str
              f_tag_end = xml.index(">", tag_pos + f_tag_start_str.bytesize)
              if f_tag_end && f_tag_end < c_end
                f_tag_slice = xml.byteslice(tag_pos, f_tag_end - tag_pos)
                is_shared = f_tag_slice.include?('t="shared"') || f_tag_slice.include?("t='shared'")
                si = is_shared ? tag_attr(f_tag_slice, ' si="') : nil
                if xml.getbyte(f_tag_end - 1) == 47 # self-closing <f ... />
                  if si && (master = shared_masters[si])
                    formula = if master[:ref] && ref && Elements::Cell._parse_ref(master[:ref]) && Elements::Cell._parse_ref(ref)
                                Xlsxrb.expand_formula(master[:formula], from_ref: master[:ref], to_ref: ref)
                              else
                                master[:formula]
                              end
                  end
                  cpos = f_tag_end + 1
                else
                  f_end = xml.index(f_tag_end_str, f_tag_end + 1)
                  if f_end && f_end <= c_end
                    formula = xml.byteslice(f_tag_end + 1, f_end - f_tag_end - 1).force_encoding("UTF-8")
                    formula = decode_xml_entities(formula) if formula.include?("&")
                    if is_shared && si
                      if formula && !formula.empty?
                        shared_masters[si] = { ref: ref, formula: formula }
                      elsif (master = shared_masters[si])
                        formula = if master[:ref] && ref && Elements::Cell._parse_ref(master[:ref]) && Elements::Cell._parse_ref(ref)
                                    Xlsxrb.expand_formula(master[:formula], from_ref: master[:ref], to_ref: ref)
                                  else
                                    master[:formula]
                                  end
                      end
                    end
                    cpos = f_end + f_tag_end_len
                  else
                    cpos = f_tag_end + 1
                  end
                end
              else
                cpos = tag_pos + 2
              end
            elsif xml.byteslice(tag_pos, is_tag_start_len) == is_tag_start_str &&
                  TAG_DELIM_BYTES.include?(xml.getbyte(tag_pos + is_tag_start_len))
              is_tag_end = xml.index(">", tag_pos + is_tag_start_len)
              if is_tag_end && is_tag_end < c_end
                if xml.getbyte(is_tag_end - 1) == 47
                  inline_str = +""
                  cpos = is_tag_end + 1
                else
                  is_end = xml.index(is_tag_end_str, is_tag_end + 1)
                  if is_end && is_end <= c_end
                    inline_str = extract_inline_text(xml, is_tag_end + 1, is_end)
                    cpos = is_end + is_tag_end_len
                  else
                    cpos = is_tag_end + 1
                  end
                end
              else
                cpos = tag_pos + is_tag_start_len
              end
            else
              # Skip unknown tag
              close = xml.index(">", tag_pos + 1)
              cpos = close ? close + 1 : c_end
            end
          end

          val_to_use = inline_str || value
          cell_source = row_source.dup
          cell_source[:cell] = ref
          block.call(Event.new(
                       type: :cell,
                       args: [ref, type, style_index, val_to_use, formula],
                       source: cell_source
                     ))

          pos = c_end + c_end_len
        end
      end

      private_class_method :fast_scan_cells_events

      def self.extract_inline_text(xml, from, to)
        xml = xml.b
        result = +""
        pos = from
        while pos < to
          tag_start = xml.index("<", pos)
          break unless tag_start && tag_start < to

          # Check self-closing tag or closing tag
          next_byte = xml.getbyte(tag_start + 1)
          if next_byte == 47 # </...
            tag_end = xml.index(">", tag_start + 2)
            break unless tag_end

            pos = tag_end + 1
            next
          end

          tag_end = xml.index(">", tag_start + 1)
          break unless tag_end && tag_end <= to

          # Skip self-closing tags (<.../>)
          if xml.getbyte(tag_end - 1) == 47
            pos = tag_end + 1
            next
          end

          tag_header = xml.byteslice(tag_start + 1, tag_end - tag_start - 1)
          tag_name = tag_header.split(/[ \t\r\n]/, 2).first || ""
          tag_localname = tag_name.include?(":") ? tag_name.split(":", 2).last : tag_name

          if tag_localname == "rPh"
            # Skip phonetic readings
            close_rph = xml.index("</#{tag_name}>", tag_end + 1) || xml.index("</rPh>", tag_end + 1)
            break unless close_rph && close_rph < to

            close_end = xml.index(">", close_rph)
            break unless close_end

            pos = close_end + 1
            next
          elsif tag_localname == "t"
            close_t = xml.index("</#{tag_name}>", tag_end + 1) || xml.index("</t>", tag_end + 1)
            break unless close_t && close_t <= to

            close_end = xml.index(">", close_t)
            break unless close_end

            text_segment = xml.byteslice(tag_end + 1, close_t - tag_end - 1).force_encoding("UTF-8")
            result << normalize_text(text_segment)
            pos = close_end + 1
            next
          else
            pos = tag_end + 1
          end
        end
        result
      end

      private_class_method :extract_inline_text

      STRICT_NUMERIC_RE = /\A[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\z/
      private_constant :STRICT_NUMERIC_RE

      # Returns str without leading and trailing whitespace, allocating a new String only
      # when there is whitespace to remove (cell values rarely have any).
      #: (String str) -> String
      def self.strip_ws(str)
        first = str.getbyte(0)
        return str if first.nil? || (first > 32 && str.getbyte(-1) > 32)

        str.strip
      end

      # Retags a String captured from the binary scan buffer as UTF-8 in place, without
      # copying. Only for Strings the caller has just created (e.g. regex captures).
      #: (String? str) -> String?
      def self.utf8!(str)
        return nil unless str

        str.force_encoding(Encoding::UTF_8)
        str.valid_encoding? ? str : str.scrub
      end

      # Returns the text of the <v> of a cell. White space around it is part of a text (the type "str"),
      # and is dropped for the other cells. A formula of that type without a <v> gives an empty text.
      #: (String? text, String? type, String? formula) -> String?
      def self.cell_text(text, type, formula)
        return utf8!(text) || (+"" if formula) if type == "str"

        utf8!(strip_ws(text)) if text
      end

      private_class_method :cell_text

      # Resolves a cell value from its type attribute and parsed XML content (<v> or <is>).
      # Consolidates parsing across fast-scan direct, row values, events, and listener paths.
      # A date in ISO 8601 becomes its serial number when +date1904+ says which date system is used.
      #: (String? type, String? raw_value, String? is_xml, Array[String | Elements::RichText | untyped] shared_strings, ?bool? date1904) -> untyped
      def self.resolve_cell_value(type, raw_value, is_xml, shared_strings, date1904 = nil)
        # The other types decode the references of their text themselves.
        raw_value = normalize_text(raw_value) if raw_value&.include?("&#") && (type.nil? || %w[s b n].include?(type))
        case type
        when "s"
          raw_value ? shared_string_at(shared_strings, raw_value) : nil
        when "b"
          if raw_value
            v = strip_ws(raw_value)
            v == "1" || v.casecmp?("true")
          end
        when "inlineStr", "str"
          if is_xml
            if (is_xml.include?("<r") || is_xml.include?(":r")) && (rt_prefix = SharedStringsParser.rich_text_prefix(is_xml))
              SharedStringsParser.parse_rich_text_runs(is_xml.b, 0, is_xml.bytesize, prefix: rt_prefix)
            else
              extract_inline_text(is_xml, 0, is_xml.bytesize)
            end
          elsif raw_value
            normalize_text(raw_value)
          end
        when "e"
          if raw_value
            code = normalize_text(raw_value)
            Elements::VALID_ERROR_CODES.include?(code) ? Elements::CellError.new(code: code) : code
          end
        when "d"
          return unless raw_value

          text = normalize_text(raw_value)
          (iso_date_serial(text, date1904) unless date1904.nil?) || text
        when "n"
          raw_value ? numeric_cell_value(raw_value) : nil
        else
          if raw_value
            text = strip_ws(raw_value)
            return nil if text.empty?

            if text.bytesize <= MAX_NUMERIC_TEXT_BYTES && text.match?(STRICT_NUMERIC_RE)
              Integer(text, 10, exception: false) ||
                Float(text, exception: false) ||
                normalize_text(raw_value)
            else
              normalize_text(raw_value)
            end
          end
        end
      end

      ISO_DATE_RE = /\A(?:(\d{4})-(\d{2})-(\d{2})(?:T(?=\d)|\z))?(?:(\d{2}):(\d{2})(?::(\d{2}(?:\.\d{1,17})?))?Z?)?\z/
      private_constant :ISO_DATE_RE

      # Returns the serial number of a date, a time, or both in ISO 8601, as Excel reads a cell with the
      # type "d". Returns nil for another text and for a date outside of the date system.
      #: (String text, bool date1904) -> (Integer | Float)?
      def self.iso_date_serial(text, date1904)
        year, month, day, hour, minute, second = ISO_DATE_RE.match(text.strip)&.captures
        return unless year || hour

        days = year ? Utils.date_to_serial(Date.new(year.to_i, month.to_i, day.to_i), date1904: date1904) : 0
        return days unless hour
        return unless hour.to_i < 24 && minute.to_i < 60 && second.to_f < 60

        days + (((hour.to_i * 3600) + (minute.to_i * 60) + second.to_f) / 86_400)
      rescue ArgumentError
        nil
      end

      private_class_method :iso_date_serial

      def self.resolve_fast_value(raw, type, shared_strings)
        resolve_cell_value(type, raw, nil, shared_strings)
      end

      private_class_method :resolve_fast_value

      # Converts the text of a numeric cell (<c t="n">) into an Integer or Float.
      # An empty <v></v> carries no value and yields nil. Text that is not an xsd:double
      # (e.g. "abc") cannot come from a conforming producer and raises ParseError
      # instead of silently becoming 0.
      #: (String raw) -> (Integer | Float)?
      def self.numeric_cell_value(raw)
        text = strip_ws(raw)
        return nil if text.empty?

        raise(ParseError, "invalid numeric cell value: #{text[0, 40].inspect}") unless text.bytesize <= MAX_NUMERIC_TEXT_BYTES && text.match?(STRICT_NUMERIC_RE)

        Integer(text, 10, exception: false) || Float(text, exception: false) ||
          raise(ParseError, "invalid numeric cell value: #{text[0, 40].inspect}")
      end

      # Excel's last row. A larger row number is not a worksheet row, and an unbounded one
      # would be built digit by digit into an arbitrarily large Integer.
      MAX_ROW_NUMBER = 1_048_576

      # Longer text is not read as a number. Excel writes numbers in at most 25 characters;
      # converting millions of digits to an Integer takes time that grows faster than their
      # number, and matching them takes memory in proportion.
      MAX_NUMERIC_TEXT_BYTES = 400
      private_constant :MAX_NUMERIC_TEXT_BYTES

      # Looks up a shared string by the index in a cell's <v>. An index that is negative or
      # too long to be one reads as an empty string, as an index past the end does.
      #: (Array[untyped] shared_strings, String raw_index) -> untyped
      def self.shared_string_at(shared_strings, raw_index)
        return "" if raw_index.bytesize > 10

        index = raw_index.to_i
        index.negative? ? "" : (shared_strings[index] || "")
      end

      # SECURITY NOTE: Decodes only standard predefined XML entities in a single pass.
      # This completely prevents "Billion Laughs" attacks (exponential entity expansion)
      # because it avoids recursive expansion and ignores custom entities entirely.
      #: (String str) -> String
      def self.decode_xml_entities(str)
        XmlBuilder.unescape(str)
      end

      #: (String str) -> String
      def self.normalize_text(str)
        utf8 = str.encoding == Encoding::BINARY ? str.dup.force_encoding(Encoding::UTF_8) : str
        utf8 = utf8.scrub unless utf8.valid_encoding?
        s = utf8.include?("<![CDATA[") ? decode_text_with_cdata(utf8) : decode_xml_entities(utf8)
        s = s.gsub("\r\n", "\n").tr("\r", "\n") if s.include?("\r")
        s
      end

      #: (String str) -> String
      def self.decode_text_with_cdata(str)
        utf8 = str.encoding == Encoding::BINARY ? str.dup.force_encoding(Encoding::UTF_8) : str
        out = +""
        pos = 0
        len = utf8.length
        while pos < len
          c_start = utf8.index("<![CDATA[", pos)
          unless c_start
            out << decode_xml_entities(utf8[pos..] || "")
            break
          end
          out << decode_xml_entities(utf8[pos...c_start] || "") if c_start > pos
          body_start = c_start + 9
          c_end = utf8.index("]]>", body_start)
          unless c_end
            out << decode_xml_entities(utf8[c_start..] || "")
            break
          end
          out << (utf8[body_start...c_end] || "")
          pos = c_end + 3
        end
        out
      end

      private_class_method :decode_text_with_cdata

      # Parses <cols> section for column definitions.
      class ColumnsListener
        include REXML::SAX2Listener

        attr_reader :columns

        def initialize
          @columns = []
          @in_cols = false
        end

        def start_element(_uri, localname, _qname, attrs)
          case localname
          when "cols"
            @in_cols = true
          when "col"
            return unless @in_cols

            col = {
              min: attrs["min"]&.to_i,
              max: attrs["max"]&.to_i,
              width: attrs["width"]&.to_f,
              hidden: attrs["hidden"] == "1" || (attrs["hidden"]&.casecmp?("true") || false),
              custom_width: attrs["customWidth"] == "1" || (attrs["customWidth"]&.casecmp?("true") || false),
              best_fit: attrs["bestFit"] == "1" || (attrs["bestFit"]&.casecmp?("true") || false),
              collapsed: attrs["collapsed"] == "1" || (attrs["collapsed"]&.casecmp?("true") || false),
              outline_level: attrs["outlineLevel"]&.to_i,
              style_index: attrs["style"]&.to_i
            }
            @columns << col
          end
        end

        def end_element(_uri, localname, _qname)
          @in_cols = false if localname == "cols"
        end

        def characters(_text); end
      end

      # rubocop:disable Style/OptionalBooleanParameter
      def self.fast_scan_rows_direct(xml_src, shared_strings, _part_name, styles = nil, date1904 = false, pad_empty_cells = false, &block)
        # rubocop:enable Style/OptionalBooleanParameter
        xml = PlainMarkup.of(xml_src).b # force ASCII-8BIT for O(1) byte indexing

        prefix, sd_open_end = sheet_data_start(xml)
        return unless prefix && sd_open_end

        sd_end_tag = "</#{prefix}sheetData>"
        sd_end = xml.index(sd_end_tag, sd_open_end)
        raise ParseError, NOT_CLOSED unless sd_end

        row_start_pattern = "<#{prefix}row"
        row_start_len = row_start_pattern.bytesize
        row_end_tag = "</#{prefix}row>"

        pos = sd_open_end + 1
        previous_end = 0
        last_row_index = -1
        shared_formulas = xml.include?('t="shared"') || xml.include?("t='shared'") ? {} : nil
        shared_pos = shared_formulas ? sd_open_end : nil

        while pos < sd_end
          row_start = xml.index(row_start_pattern, pos)
          break unless row_start && row_start < sd_end

          nb = xml.getbyte(row_start + row_start_len)
          unless TAG_DELIM_BYTES.include?(nb)
            pos = row_start + row_start_len
            next
          end
          raise ParseError, NOT_CLOSED if row_start < previous_end

          tag_end = xml.index(">", row_start + row_start_len)
          raise ParseError, NOT_CLOSED unless tag_end

          is_self_closing = xml.getbyte(tag_end - 1) == 47

          row_index = nil
          has_custom_attrs = false
          ri = row_start + row_start_len
          while ri < tag_end
            rb = xml.getbyte(ri)
            if rb == 114 && xml.getbyte(ri + 1) == 61 && xml.getbyte(ri + 2) == 34 # r="
              ri += 3
              parsed_r = 0
              while ri < tag_end
                cb = xml.getbyte(ri)
                break unless cb.between?(48, 57)

                parsed_r = (parsed_r * 10) + (cb - 48)
                raise ParseError, "row number exceeds #{MAX_ROW_NUMBER}" if parsed_r > MAX_ROW_NUMBER

                ri += 1
              end
              row_index = parsed_r - 1
            elsif ROW_ATTR_START_BYTES.include?(rb) # 'h', 'c', 'o', 's' for ht, customHeight, hidden, outlineLevel, s
              has_custom_attrs = true
              ri += 1
            else
              ri += 1
            end
          end

          row_index ||= last_row_index + 1
          last_row_index = row_index

          attrs = if has_custom_attrs
                    row_tag = xml.byteslice(row_start, tag_end - row_start)
                    extract_row_attrs(row_tag)
                  else
                    EMPTY_HASH
                  end

          if is_self_closing
            row_obj = StreamRow.fast_create(
              row_index,
              EMPTY_BINARY,
              0,
              0,
              shared_strings,
              prefix,
              attrs[:height],
              attrs[:hidden] || false,
              attrs[:custom_height] || false,
              attrs[:outline_level],
              attrs[:style_index],
              styles,
              date1904,
              attrs[:collapsed] || false,
              pad_empty_cells,
              nil
            )
            block.call(row_obj)
            pos = tag_end + 1
            next
          end

          row_end = xml.index(row_end_tag, tag_end + 1)
          raise ParseError, NOT_CLOSED unless row_end && row_end < sd_end

          if shared_formulas && shared_pos
            # The place that was found is kept until a row passes it. A search from each row would go to
            # the end of the sheet for every row after the last shared formula.
            shared_pos = xml.byteindex("shared", tag_end + 1) if shared_pos <= tag_end
            record_shared_masters(xml, tag_end + 1, row_end, shared_formulas, row_index) if shared_pos && shared_pos < row_end
          end

          row_obj = StreamRow.fast_create(
            row_index,
            xml,
            tag_end + 1,
            row_end,
            shared_strings,
            prefix,
            attrs[:height],
            attrs[:hidden] || false,
            attrs[:custom_height] || false,
            attrs[:outline_level],
            attrs[:style_index],
            styles,
            date1904,
            attrs[:collapsed] || false,
            pad_empty_cells,
            shared_formulas
          )
          block.call(row_obj)

          # The search for the next row goes through this one, to find a row that starts in it.
          pos = tag_end + 1
          previous_end = row_end
        end
      end

      private_class_method :fast_scan_rows_direct

      # Bytes of one row, or of markup between rows, held while streaming a worksheet.
      MAX_STREAM_BUFFER_BYTES = 50 * 1024 * 1024
      private_constant :MAX_STREAM_BUFFER_BYTES

      # rubocop:disable Style/OptionalBooleanParameter
      def self.scan_rows_stream(source, shared_strings, _part_name, styles = nil, date1904 = false, pad_empty_cells = false, &block)
        # rubocop:enable Style/OptionalBooleanParameter
        buffer = +""
        buffer.force_encoding(Encoding::BINARY)
        in_sheet_data = false
        root_found = false
        prefix = ""
        row_start_pattern = "<row"
        row_start_len = 4
        row_end_tag = "</row>"
        row_end_len = 6
        sd_end_tag = "</sheetData>"
        last_row_index = -1
        shared_formulas = nil
        # SECURITY NOTE: The buffer is searched again each time a chunk is added. These hold
        # how far the previous searches got without a match, so that a row or a stretch of
        # other markup spanning many chunks is searched once, not once per chunk.
        sd_end_scan_from = 0
        row_end_scan_from = 0

        markup = PlainMarkup.new

        push_chunk = lambda do |chunk|
          return if in_sheet_data == :closed
          return if chunk.nil? || chunk.empty?

          buffer << markup.push(chunk)

          unless in_sheet_data
            # Every tag in the buffer is whole, so what is before the rows is not needed again.
            sd_start = buffer.byteindex(SHEET_DATA_START)
            unless sd_start
              root_found ||= SHEET_ROOT.match?(buffer)
              buffer.clear
              return
            end

            prefix = ::Regexp.last_match(1).to_s
            sd_open_end = buffer.byteindex(">", sd_start) or raise ParseError, NOT_CLOSED

            if buffer.getbyte(sd_open_end - 1) == 47
              in_sheet_data = :closed
              buffer.clear
              return
            end

            row_start_pattern = "<#{prefix}row"
            row_start_len = row_start_pattern.bytesize
            row_end_tag = "</#{prefix}row>"
            row_end_len = row_end_tag.bytesize
            sd_end_tag = "</#{prefix}sheetData>"

            buffer.slice!(0..sd_open_end)
            in_sheet_data = true
          end

          pos = 0
          last_consumed_pos = 0
          sd_end_pos = buffer.index(sd_end_tag, sd_end_scan_from)
          sd_end_scan_from = sd_end_pos || [buffer.bytesize - sd_end_tag.bytesize, 0].max

          next_row = nil #: Integer?

          loop do
            row_start = next_row || buffer.index(row_start_pattern, pos)
            next_row = nil

            if sd_end_pos && (row_start.nil? || sd_end_pos < row_start)
              in_sheet_data = :closed
              buffer.clear
              return
            end

            if row_start.nil?
              # No row starts here: keep only the end, which may hold the start of a tag.
              keep_from = buffer.bytesize - [row_start_len, sd_end_tag.bytesize].max
              last_consumed_pos = keep_from if keep_from > last_consumed_pos
              break
            end

            next_pos = row_start + row_start_len
            if next_pos >= buffer.bytesize
              last_consumed_pos = row_start if row_start > last_consumed_pos
              break
            end

            nb = buffer.getbyte(next_pos)
            unless TAG_DELIM_BYTES.include?(nb)
              # Another element whose name starts with "row": nothing before it is needed.
              pos = next_pos
              last_consumed_pos = pos
              next
            end

            tag_end = buffer.index(">", next_pos)
            break if tag_end.nil?

            is_self_closing = buffer.getbyte(tag_end - 1) == 47

            unless is_self_closing
              row_end_from = tag_end + 1
              row_end_from = row_end_scan_from if row_end_scan_from > row_end_from
              row_end_scan_from = 0
              row_end = buffer.index(row_end_tag, row_end_from)
              if row_end.nil?
                # The row continues in the next chunk. It will then start where the consumed
                # part of the buffer ends, so the position is kept relative to that.
                row_end_scan_from = [buffer.bytesize - row_end_len - last_consumed_pos, 0].max
                break
              end
              next_row = buffer.index(row_start_pattern, tag_end + 1)
              raise ParseError, NOT_CLOSED if next_row && next_row < row_end && TAG_DELIM_BYTES.include?(buffer.getbyte(next_row + row_start_len))
            end

            row_index = nil
            has_custom_attrs = false
            ri = row_start + row_start_len
            while ri < tag_end
              rb = buffer.getbyte(ri)
              if rb == 114 && buffer.getbyte(ri + 1) == 61 && buffer.getbyte(ri + 2) == 34 # r="
                ri += 3
                parsed_r = 0
                while ri < tag_end
                  cb = buffer.getbyte(ri)
                  break unless cb.between?(48, 57)

                  parsed_r = (parsed_r * 10) + (cb - 48)
                  raise ParseError, "row number exceeds #{MAX_ROW_NUMBER}" if parsed_r > MAX_ROW_NUMBER

                  ri += 1
                end
                row_index = parsed_r - 1
              elsif ROW_ATTR_START_BYTES.include?(rb)
                has_custom_attrs = true
                ri += 1
              else
                ri += 1
              end
            end

            row_index ||= last_row_index + 1
            last_row_index = row_index

            attrs = if has_custom_attrs
                      row_tag = buffer.byteslice(row_start, tag_end - row_start)
                      extract_row_attrs(row_tag)
                    else
                      EMPTY_HASH
                    end

            if is_self_closing
              row_obj = StreamRow.fast_create(
                row_index,
                EMPTY_BINARY,
                0,
                0,
                shared_strings,
                prefix,
                attrs[:height],
                attrs[:hidden] || false,
                attrs[:custom_height] || false,
                attrs[:outline_level],
                attrs[:style_index],
                styles,
                date1904,
                attrs[:collapsed] || false,
                pad_empty_cells,
                nil
              )
              block.call(row_obj)
              pos = tag_end + 1
              last_consumed_pos = pos
              next
            end

            cells_xml = buffer.byteslice(tag_end + 1, row_end - (tag_end + 1))
            if cells_xml.include?('t="shared"') || cells_xml.include?("t='shared'")
              shared_formulas ||= {}
              record_shared_masters(cells_xml, 0, cells_xml.bytesize, shared_formulas, row_index)
            end
            row_obj = StreamRow.fast_create(
              row_index,
              cells_xml,
              0,
              cells_xml.bytesize,
              shared_strings,
              prefix,
              attrs[:height],
              attrs[:hidden] || false,
              attrs[:custom_height] || false,
              attrs[:outline_level],
              attrs[:style_index],
              styles,
              date1904,
              attrs[:collapsed] || false,
              pad_empty_cells,
              shared_formulas
            )
            block.call(row_obj)

            pos = row_end + row_end_len
            last_consumed_pos = pos
          end

          if last_consumed_pos.positive?
            buffer.slice!(0...last_consumed_pos)
            sd_end_scan_from = [sd_end_scan_from - last_consumed_pos, 0].max
          end
          raise ParseError, "malformed worksheet XML: a row or tag exceeds #{MAX_STREAM_BUFFER_BYTES} bytes" if buffer.bytesize > MAX_STREAM_BUFFER_BYTES
        end

        catch(:done) do
          if source.respond_to?(:each_chunk)
            source.each_chunk(65_536) do |chunk|
              push_chunk.call(chunk)
              throw :done if in_sheet_data == :closed
            end
          elsif source.respond_to?(:read)
            while (chunk = source.read(65_536))
              break if chunk.empty?

              push_chunk.call(chunk)
              break if in_sheet_data == :closed
            end
          elsif source.respond_to?(:call)
            source.call do |chunk|
              push_chunk.call(chunk)
              throw :done if in_sheet_data == :closed
            end
          elsif source.respond_to?(:each)
            source.each do |chunk|
              push_chunk.call(chunk)
              break if in_sheet_data == :closed
            end
          else
            raise ArgumentError, "Unsupported stream source: #{source.class}"
          end
        end
        raise ParseError, NOT_CLOSED if in_sheet_data == true
        raise ParseError, NO_WORKSHEET unless in_sheet_data || root_found
      end

      private_class_method :scan_rows_stream

      COL_LETTERS = (0...16_384).map do |index|
        result = +""
        i = index
        loop do
          result.prepend(("A".ord + (i % 26)).chr)
          i = (i / 26) - 1
          break if i.negative?
        end
        result.freeze
      end.freeze

      COL_MAP = (0...16_384).to_h do |idx|
        [COL_LETTERS[idx], idx]
      end.freeze

      FORMULA_TYPE_MAP = { "shared" => :shared, "array" => :array, "dataTable" => :data_table }.freeze
      private_constant :FORMULA_TYPE_MAP

      # Captures r, s, and t directly when they appear in the order Excel and xlsxrb write them
      # (groups 1 to 3). Any other attribute set or order falls back to capturing the raw
      # attribute string (group 4, or group 9 for a self-closing cell) for ATTR_* lookups.
      CELL_FAST_RE = %r{<(?:[a-zA-Z0-9_.-]+:)?c(?:\s+r="([A-Za-z0-9]+)"(?:\s+s="(\d+)")?(?:\s+t="([a-zA-Z]+)")?\s*|\b([^>]*(?<!/)))>\s*(?:<(?:[a-zA-Z0-9_.-]+:)?f(?:\s+([^>]*?))?(?:/>|>([^<]*)</(?:[a-zA-Z0-9_.-]+:)?f>)\s*)?(?:<(?:[a-zA-Z0-9_.-]+:)?v(?:\s[^>]*+)?>([^<]*)</(?:[a-zA-Z0-9_.-]+:)?v>\s*)?(?:<(?:[a-zA-Z0-9_.-]+:)?is\s*((?=/)|>.*?(?=</(?:[a-zA-Z0-9_.-]+:)?is>))(?:/>|</(?:[a-zA-Z0-9_.-]+:)?is>)\s*)?.*?</(?:[a-zA-Z0-9_.-]+:)?c>|<(?:[a-zA-Z0-9_.-]+:)?c\b([^>]*)/?>}m
      CELL_GENERIC_RE = %r{<(?:[a-zA-Z0-9_.-]+:)?c\b([^>]*?)(?:>\s*(?:<(?:[a-zA-Z0-9_.-]+:)?f(?:\s+([^>]*?))?(?:/>|>([^<]*)</(?:[a-zA-Z0-9_.-]+:)?f>)\s*)?(?:<(?:[a-zA-Z0-9_.-]+:)?v(?:\s[^>]*+)?>([^<]*)</(?:[a-zA-Z0-9_.-]+:)?v>\s*)?(?:<(?:[a-zA-Z0-9_.-]+:)?is\s*((?=/)|>.*?(?=</(?:[a-zA-Z0-9_.-]+:)?is>))(?:/>|</(?:[a-zA-Z0-9_.-]+:)?is>)\s*)?.*?</(?:[a-zA-Z0-9_.-]+:)?c>|/>)}m
      ATTR_R = /\br="([A-Za-z0-9]+)"/
      ATTR_T = /\bt="([a-zA-Z]+)"/
      ATTR_S = /\bs="(\d+)"/
      CELL_METADATA_RE = /\bcm="[1-9]/
      private_constant :CELL_METADATA_RE

      # The types of the cells that scan_plain_cells reads, by the byte in their t attribute.
      PLAIN_CELL_TYPES = %w[s b n].to_h { |type| [type.ord, type] }.freeze
      PLAIN_DECIMAL_RE = /\A-?\d{1,17}\.\d{1,17}\z/
      # How often scan_plain_cells goes on with a row after a cell that it does not read. Where it stops, a
      # search can have gone to the end of the row, so without a limit a row of cells that it does not read
      # would take a time that grows with the square of their number. A scan that reads no cell counts as
      # IDLE_SCAN_COST of them: the cells of such a row are mostly formulas, and it is read faster without.
      MAX_SCANS = 64
      IDLE_SCAN_COST = 32
      private_constant :PLAIN_CELL_TYPES, :PLAIN_DECIMAL_RE, :MAX_SCANS, :IDLE_SCAN_COST

      CELL_CLOSE_RE = %r{</(?:[a-zA-Z0-9_.-]+:)?c>}
      UNCLOSED_CELL_RE = %r{<(?:[a-zA-Z0-9_.-]+:)?c(?:\s[^>]*)?(?<!/)>}
      INLINE_STRING_OPEN_RE = %r{<(?:[a-zA-Z0-9_.-]+:)?is(?:\s[^>]*)?(?<!/)>}
      INLINE_STRING_CLOSE_RE = %r{</(?:[a-zA-Z0-9_.-]+:)?is>}
      private_constant :CELL_CLOSE_RE, :UNCLOSED_CELL_RE, :INLINE_STRING_OPEN_RE, :INLINE_STRING_CLOSE_RE

      # Raises ParseError for a row whose last <c> or <is> start tag has no end tag.
      #
      # SECURITY NOTE: CELL_FAST_RE looks ahead for </c> and </is>. For a start tag with no end
      # tag after it, that search runs to the end of the row and fails, once per such tag, so
      # a row of 40,000 unclosed <c> tags (a 3 KB file) took minutes. Every search made here
      # is a single pass over the row.
      #: (String chunk) -> void
      def self.verify_cells_closed!(chunk)
        inline = chunk.include?("<is") || chunk.include?(":is")
        return if !inline && chunk.end_with?("</c>")

        last_close = chunk.byterindex(CELL_CLOSE_RE)
        tail_from = last_close ? last_close + 2 : 0
        raise ParseError, "malformed worksheet XML: <c> element is not closed" if chunk.byteindex(UNCLOSED_CELL_RE, tail_from)
        return unless inline

        last_close = chunk.byterindex(INLINE_STRING_CLOSE_RE)
        tail_from = last_close ? last_close + 2 : 0
        raise ParseError, "malformed worksheet XML: <is> element is not closed" if chunk.byteindex(INLINE_STRING_OPEN_RE, tail_from)
      end

      private_class_method :verify_cells_closed!

      # Returns the bytes of a row with every sequence that is not UTF-8 replaced by U+FFFD,
      # so that the text, formulas, and attributes cut from it are valid strings. A row that
      # is valid, as nearly all are, is returned as is.
      #: (String chunk) -> String
      def self.scrub_row(chunk)
        return chunk if chunk.ascii_only?

        encoding = chunk.encoding
        chunk.force_encoding(Encoding::UTF_8)
        chunk = chunk.scrub unless chunk.valid_encoding?
        chunk.force_encoding(encoding)
      end

      private_class_method :scrub_row

      def self.fast_parse_cells_direct(xml, from, to, shared_strings, row_source, prefix = "")
        cells = []
        fast_scan_cells_direct(xml, from, to, shared_strings, row_source, prefix) { |c| cells << c }
        cells
      end

      # Parses a `<f ...>` element with attributes into an `Elements::Formula`,
      # registering or expanding shared formulas when `shared_formulas` is present.
      #: (String f_attrs, String? raw_f, String? cell_ref, Hash[Integer, Hash[Symbol, untyped]]? shared_formulas, ?cached_value: untyped, ?cell_attrs: String?) -> Elements::Formula?
      def self.build_formula_from_attrs(f_attrs, raw_f, cell_ref, shared_formulas, cached_value: nil, cell_attrs: nil)
        attrs_padded = " #{f_attrs}"
        raw_type = tag_attr(attrs_padded, ' t="') || tag_attr(attrs_padded, " t='")
        f_type = raw_type ? FORMULA_TYPE_MAP[raw_type] : nil
        f_ref = decoded_attr(attrs_padded, ' ref="')
        si_str = tag_attr(attrs_padded, ' si="') || tag_attr(attrs_padded, " si='")
        f_si = si_str&.to_i
        expr = raw_f ? FormulaNames.from_file(normalize_text(utf8!(strip_ws(raw_f)))) : +""
        if f_type == :shared && f_si && shared_formulas
          if !expr.empty?
            shared_formulas[f_si] = { place: cell_ref && Elements::Cell._parse_ref(cell_ref), expression: expr }
          elsif (master = shared_formulas[f_si]) && cell_ref
            from_row, from_column = master[:place]
            row, column = Elements::Cell._parse_ref(cell_ref)
            expr = if from_row && row
                     (master[:template] ||= FormulaTemplate.new(master[:expression])).shift(row - from_row, column - from_column)
                   else
                     master[:expression]
                   end
          end
        end
        return nil if expr.empty? && f_type.nil?

        Elements::Formula.new(
          expression: expr,
          cached_value: cached_value,
          type: f_type,
          ref: f_ref,
          shared_index: f_si,
          calculate_always: (true if attrs_padded.include?(' ca="1"') || attrs_padded.include?(' ca="true"')),
          always_calculate_array: (true if attrs_padded.include?(' aca="1"') || attrs_padded.include?(' aca="true"')),
          assign_to_name: (true if attrs_padded.include?(' bx="1"') || attrs_padded.include?(' bx="true"')),
          data_table_2d: (true if attrs_padded.include?(' dt2D="1"') || attrs_padded.include?(' dt2D="true"')),
          data_table_row: (true if attrs_padded.include?(' dtr="1"') || attrs_padded.include?(' dtr="true"')),
          data_table_ref1: decoded_attr(attrs_padded, ' r1="'),
          data_table_ref2: decoded_attr(attrs_padded, ' r2="'),
          # The metadata of a cell with an array formula say that it spills. There is no other kind of them.
          dynamic: (true if f_type == :array && cell_attrs&.match?(CELL_METADATA_RE))
        )
      end

      private_class_method :build_formula_from_attrs

      # The cached result of a formula. A file can store it as a rich string, which a
      # formula does not take as its cached value, so the text of the string is kept.
      #: (untyped value) -> untyped
      def self.cached_formula_value(value)
        value.is_a?(Elements::RichText) ? value.to_s : value
      end
      private_class_method :cached_formula_value

      # Records shared formula masters from a row slice before yielding StreamRow
      # so forward-iterated or skipped rows still populate shared masters for later slaves.
      #: (String xml, Integer from, Integer to, Hash[Integer, Hash[Symbol, untyped]] shared_formulas, Integer row_idx) -> void
      def self.record_shared_masters(xml, from, to, shared_formulas, row_idx)
        chunk = scrub_row(xml.byteslice(from, to - from))
        col_idx = 0
        matched_any = false
        chunk.scan(CELL_FAST_RE) do |r, _s, _t, attrs_str, f_attrs, f, _v, _is, self_attrs|
          matched_any = true
          r ||= (attrs_str || self_attrs || "")[ATTR_R, 1]
          c_idx = resolve_cell_col_index(r, col_idx)
          col_idx = c_idx + 1
          next unless f_attrs && f && !f.empty? && (f_attrs.include?('t="shared"') || f_attrs.include?("t='shared'"))

          build_formula_from_attrs(f_attrs, f, r || "#{COL_LETTERS[c_idx]}#{row_idx + 1}", shared_formulas)
        end
        return if matched_any

        col_idx = 0
        chunk.scan(CELL_GENERIC_RE) do |attrs, f_attrs, f, _v, _is|
          r = attrs[ATTR_R, 1]
          c_idx = resolve_cell_col_index(r, col_idx)
          col_idx = c_idx + 1
          next unless f_attrs && f && !f.empty? && (f_attrs.include?('t="shared"') || f_attrs.include?("t='shared'"))

          build_formula_from_attrs(f_attrs, f, r || "#{COL_LETTERS[c_idx]}#{row_idx + 1}", shared_formulas)
        end
      end

      private_class_method :record_shared_masters

      #: (String? ref, Integer col_idx) -> Integer
      def self.resolve_cell_col_index(ref, col_idx)
        return col_idx unless ref

        expected_letter = COL_LETTERS[col_idx]
        if expected_letter && ref.start_with?(expected_letter) && (digit = ref.getbyte(expected_letter.bytesize)) && digit >= 48 && digit <= 57
          col_idx
        else
          c_len = 0
          c_len += 1 while (b = ref.getbyte(c_len)) && (b.between?(65, 90) || b.between?(97, 122))
          col_letters = ref.byteslice(0, c_len).upcase
          COL_MAP[col_letters] || col_idx
        end
      end

      private_class_method :resolve_cell_col_index

      # Reads the cells of a row from the byte +pos+ on that are written as Excel and xlsxrb write a cell
      # without a formula: <c r="B2" s="1" t="s"><v>0</v></c>, or <c r="B2" s="1"/> when empty.
      # It stops at the first cell written in any other way, which is left to CELL_FAST_RE. +next_col+ is the
      # column index expected at +pos+, which it returns when it reads no cell.
      # It works on byte offsets, because the Array of captures of a regular expression and a
      # String for each attribute took most of the time of reading a row. A part with a fixed text
      # is compared with one call of byteindex, which takes less time without YJIT than a call of
      # getbyte for each byte. The scan ends at the first one that is not found where it should be.
      # Yields the column index, the style index, the value, and the raw value of each cell, and
      # returns the offset it stopped at and the column index expected next.
      #: (String chunk, Array[untyped] shared_strings, bool raw, ?Integer pos, ?Integer next_col) { (Integer, Integer?, untyped, String?) -> void } -> [Integer, Integer]
      def self.scan_plain_cells(chunk, shared_strings, raw, pos = 0, next_col = 0)
        row_ref = nil #: String? # the row number and the quote after it, which all cells have
        while chunk.byteindex('<c r="', pos) == pos
          i = pos + 6
          col = 0
          while (byte = chunk.getbyte(i)) && byte >= 65 && byte <= 90 && col <= 16_384
            col = (col * 26) + byte - 64
            i += 1
          end
          break if col.zero? || col > 16_384

          if row_ref
            # A cell with the number of another row ends the scan, so that the search for the
            # number past this cell happens once at most.
            break unless chunk.byteindex(row_ref, i) == i

            i += row_ref.bytesize
          else
            digits_from = i
            i += 1 while (byte = chunk.getbyte(i)) && byte >= 48 && byte <= 57
            break unless byte == 34 && i > digits_from

            i += 1
            row_ref = chunk.byteslice(digits_from, i - digits_from)
          end
          style_idx = nil
          if chunk.getbyte(i) == 32 && chunk.getbyte(i + 1) == 115 && chunk.byteindex(' s="', i) == i
            quote = chunk.byteindex('"', i + 4)
            break unless quote && (style_idx = plain_integer(chunk, i + 4, quote)) && !style_idx.negative?

            i = quote + 1
          end
          type = nil
          if chunk.getbyte(i) == 32 && chunk.getbyte(i + 1) == 116 && chunk.byteindex(' t="', i) == i
            break unless chunk.getbyte(i + 5) == 34 && (type = PLAIN_CELL_TYPES[chunk.getbyte(i + 4)])

            i += 6
          end

          if chunk.getbyte(i) == 47 && chunk.getbyte(i + 1) == 62 # />
            pos = i + 2
            value = nil
            raw_value = nil
          else
            break unless chunk.byteindex("><v>", i) == i

            from = i + 4
            to = chunk.byteindex("<", from)
            break unless to && chunk.byteindex("</v></c>", to) == to

            pos = to + 8
            number = plain_integer(chunk, from, to)
            if number && (type.nil? || type == "n")
              value = number
              raw_value = raw ? utf8!(chunk.byteslice(from, to - from)).freeze : nil
            elsif number && type == "s" && !number.negative? && to - from <= 10
              value = (shared_strings[number] || "").freeze
              raw_value = value.to_s.freeze
            elsif type == "b" && to - from == 1 && number&.between?(0, 1)
              value = number == 1
              raw_value = value ? "1" : "0"
            else
              text = cell_text(chunk.byteslice(from, to - from), type, nil)
              if type.nil? && text.match?(PLAIN_DECIMAL_RE)
                value = Float(text)
                raw_value = text.freeze
              else
                value = resolve_cell_value(type, text, nil, shared_strings).freeze
                raw_value = (type == "s" ? value.to_s : normalize_text(text)).freeze
              end
            end
          end

          yield col - 1, style_idx, value, raw_value
          next_col = col
        end
        [pos, next_col]
      end

      private_class_method :scan_plain_cells

      # Reads the bytes from +from+ up to +to+ as an Integer of at most 18 digits without making a
      # String, or returns nil when they are anything else.
      #: (String chunk, Integer from, Integer to) -> Integer?
      def self.plain_integer(chunk, from, to)
        negative = chunk.getbyte(from) == 45
        from += 1 if negative
        return nil if from >= to || to - from > 18

        number = 0
        while from < to
          digit = chunk.getbyte(from) - 48
          return nil if digit.negative? || digit > 9

          number = (number * 10) + digit
          from += 1
        end
        negative ? -number : number
      end

      private_class_method :plain_integer

      # rubocop:disable Style/OptionalBooleanParameter
      def self.fast_scan_cells_direct(xml, from, to, shared_strings, row_source, _prefix = "", styles = nil, date1904 = false, shared_formulas = nil, &)
        # rubocop:enable Style/OptionalBooleanParameter
        chunk = scrub_row(xml.byteslice(from, to - from))
        row_idx = row_source.is_a?(Hash) ? row_source[:row] : row_source
        pos, col_idx = scan_plain_cells(chunk, shared_strings, true) do |c_idx, style_idx, val, raw_val|
          fmt_code = NumberFormatter._format_code_for(style_idx, styles) if styles && style_idx
          yield Elements::Cell.fast_create(row_idx, c_idx, val, style_idx, nil, raw_val, fmt_code, date1904)
        end
        return if pos == chunk.bytesize

        chunk = chunk.byteslice(pos..) if pos.positive?
        verify_cells_closed!(chunk)
        # The same as the block of the first scan. A row that is read by that block alone, as most are, takes less time
        # with a block than with a Proc.
        plain_cell = lambda do |c_idx, style_idx, val, raw_val|
          fmt_code = NumberFormatter._format_code_for(style_idx, styles) if styles && style_idx
          yield Elements::Cell.fast_create(row_idx, c_idx, val, style_idx, nil, raw_val, fmt_code, date1904)
        end
        pos = 0
        scans_left = MAX_SCANS

        while chunk.byteindex(CELL_FAST_RE, pos)
          match = Regexp.last_match #: MatchData
          pos = match.byteend(0)
          r, s, t, attrs_str, f_attrs, f, v, is, self_attrs = match.captures
          unless r
            raw_attrs = attrs_str || self_attrs || ""
            r = raw_attrs[ATTR_R, 1]
            s = raw_attrs.include?('s="') ? raw_attrs[ATTR_S, 1] : nil
            t = raw_attrs.include?('t="') ? raw_attrs[ATTR_T, 1] : nil
          end
          style_idx = s&.to_i
          ref = r
          c_idx = resolve_cell_col_index(ref, col_idx)
          col_idx = c_idx + 1
          v = cell_text(v, t, f_attrs || f)
          f = utf8!(strip_ws(f)) if f

          val = resolve_cell_value(t, v, is, shared_strings, date1904).freeze

          # A shared string cell stores an index into the shared strings, which says nothing
          # to a caller, so its raw value is the text, as it is for an inline string.
          raw_val = if is
                      extract_inline_text(is, 0, is.bytesize)
                    elsif t == "s" && val
                      val.to_s
                    elsif v
                      normalize_text(v)
                    end.freeze

          formula_val = if f_attrs
                          cell_ref = ref || "#{COL_LETTERS[c_idx]}#{row_idx + 1}"
                          build_formula_from_attrs(f_attrs, f, cell_ref, shared_formulas, cached_value: cached_formula_value(val), cell_attrs: attrs_str)
                        elsif f
                          expr = FormulaNames.from_file(normalize_text(f))
                          expr.empty? ? nil : Elements::Formula.new(expression: expr, cached_value: cached_formula_value(val))
                        end
          # The variables of a loop keep what the cell before gave them, so this one is set in any case.
          fmt_code = styles && style_idx ? NumberFormatter._format_code_for(style_idx, styles) : nil
          yield Elements::Cell.fast_create(row_idx, c_idx, val, style_idx, formula_val, raw_val, fmt_code, date1904)
          next unless scans_left.positive?

          stopped_at = pos
          pos, col_idx = scan_plain_cells(chunk, shared_strings, true, pos, col_idx, &plain_cell)
          scans_left -= pos == stopped_at ? IDLE_SCAN_COST : 1
        end

        return if pos.positive? || (!chunk.include?("<c") && !chunk.include?(":c"))

        # Fallback for non-standard attribute ordering
        chunk.scan(CELL_GENERIC_RE) do |attrs, f_attrs, f, v, is|
          r = attrs[ATTR_R, 1]
          t = attrs[ATTR_T, 1]
          s = attrs[ATTR_S, 1]

          c_idx = resolve_cell_col_index(r, col_idx)
          col_idx = c_idx + 1
          v = cell_text(v, t, f_attrs || f)
          f = utf8!(strip_ws(f)) if f

          val = resolve_cell_value(t, v, is, shared_strings, date1904).freeze

          # A shared string cell stores an index into the shared strings, which says nothing
          # to a caller, so its raw value is the text, as it is for an inline string.
          raw_val = if is
                      extract_inline_text(is, 0, is.bytesize)
                    elsif t == "s" && val
                      val.to_s
                    elsif v
                      normalize_text(v)
                    end.freeze

          style_idx = s&.to_i
          formula_val = if f_attrs
                          cell_ref = r || "#{COL_LETTERS[c_idx]}#{row_idx + 1}"
                          build_formula_from_attrs(f_attrs, f, cell_ref, shared_formulas, cached_value: cached_formula_value(val), cell_attrs: attrs)
                        elsif f
                          expr = FormulaNames.from_file(normalize_text(f))
                          expr.empty? ? nil : Elements::Formula.new(expression: expr, cached_value: cached_formula_value(val))
                        end
          fmt_code = NumberFormatter._format_code_for(style_idx, styles) if styles && style_idx
          cell = Elements::Cell.fast_create(row_idx, c_idx, val, style_idx, formula_val, raw_val, fmt_code, date1904)
          yield cell
        end
      end

      # rubocop:disable Style/OptionalBooleanParameter
      #: (String xml, Integer from, Integer to, Array[String | Elements::RichText | untyped] shared_strings, ?untyped styles, ?bool date1904, ?type_cast: bool) -> Array[untyped]
      def self.fast_scan_row_values(xml, from, to, shared_strings, styles = nil, date1904 = false, type_cast: false)
        # rubocop:enable Style/OptionalBooleanParameter
        chunk = xml.byteslice(from, to - from)
        return Elements::EMPTY_ARRAY if chunk.nil? || chunk.empty?

        chunk = scrub_row(chunk)
        row_values = []
        pos, col_idx = scan_plain_cells(chunk, shared_strings, false) do |c_idx, style_idx, val, _raw_val|
          val = cast_serial(val, style_idx, styles, date1904) if type_cast && style_idx && styles && val.is_a?(Numeric)
          row_values[c_idx] = val.freeze
        end
        return row_values.freeze if pos == chunk.bytesize

        chunk = chunk.byteslice(pos..) if pos.positive?
        verify_cells_closed!(chunk)
        # The same as the block of the first scan. A row that is read by that block alone, as most are, takes less time
        # with a block than with a Proc.
        plain_cell = lambda do |c_idx, style_idx, val, _raw_val|
          val = cast_serial(val, style_idx, styles, date1904) if type_cast && style_idx && styles && val.is_a?(Numeric)
          row_values[c_idx] = val.freeze
        end
        pos = 0
        scans_left = MAX_SCANS

        while chunk.byteindex(CELL_FAST_RE, pos)
          match = Regexp.last_match #: MatchData
          pos = match.byteend(0)
          r, s_val, t, attrs_str, f_attrs, f, v, is, self_attrs = match.captures
          unless r
            raw_attrs = attrs_str || self_attrs || ""
            r = raw_attrs[ATTR_R, 1]
            s_val = raw_attrs.include?('s="') ? raw_attrs[ATTR_S, 1] : nil
            t = raw_attrs.include?('t="') ? raw_attrs[ATTR_T, 1] : nil
          end
          ref = r
          c_idx = resolve_cell_col_index(ref, col_idx)
          col_idx = c_idx + 1
          v = cell_text(v, t, f_attrs || f)

          val = resolve_cell_value(t, v, is, shared_strings, date1904)

          val = cast_serial(val, s_val.to_i, styles, date1904) if type_cast && s_val && styles && val.is_a?(Numeric)
          row_values[c_idx] = val.freeze
          next unless scans_left.positive?

          stopped_at = pos
          pos, col_idx = scan_plain_cells(chunk, shared_strings, false, pos, col_idx, &plain_cell)
          scans_left -= pos == stopped_at ? IDLE_SCAN_COST : 1
        end

        return row_values.freeze if pos.positive? || (!chunk.include?("<c") && !chunk.include?(":c"))

        # Fallback for non-standard attribute ordering
        chunk.scan(CELL_GENERIC_RE) do |attrs, f_attrs, f, v, is|
          r = attrs[ATTR_R, 1]
          t = attrs[ATTR_T, 1]
          s = attrs[ATTR_S, 1]

          c_idx = resolve_cell_col_index(r, col_idx)
          col_idx = c_idx + 1
          v = cell_text(v, t, f_attrs || f)

          val = resolve_cell_value(t, v, is, shared_strings, date1904)

          val = cast_serial(val, s.to_i, styles, date1904) if type_cast && s && styles && val.is_a?(Numeric)
          row_values[c_idx] = val.freeze
        end

        row_values.freeze
      end

      # Converts the serial number of a cell with a date or time format into a Date or Time. A
      # number that is out of their range is returned as it is.
      #: (Integer | Float value, Integer style_idx, untyped styles, bool date1904) -> untyped
      def self.cast_serial(value, style_idx, styles, date1904)
        case NumberFormatter._format_type_for(style_idx, styles)
        when :date then Utils.serial_to_date(value, date1904: date1904)
        when :datetime, :time then Utils.serial_to_datetime(value, date1904: date1904)
        else value
        end
      rescue StandardError
        value
      end

      private_class_method :cast_serial

      # Counts raw XML cell elements within a row slice without allocating Cell objects or padded placeholders.
      #
      # @api private
      #: (String xml, Integer from, Integer to) -> Integer
      def self.count_row_cells(xml, from, to)
        return 0 if from >= to

        chunk = scrub_row(xml.byteslice(from, to - from))
        count = 0
        chunk.scan(CELL_FAST_RE) { count += 1 }
        count
      end

      private_class_method :fast_parse_cells_direct
    end
  end
end
