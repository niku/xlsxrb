# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "time"

module Xlsxrb
  # Formats cell values according to OpenXML formatCode strings.
  # Evaluates and converts numeric, currency, percentage, date/time, scientific,
  # and accounting format patterns into string representations.
  #
  # @api public
  module NumberFormatter
    # Built-in date and time format code strings.
    DATE_PATTERNS = [
      "mm-dd-yy", "d-mmm-yy", "d-mmm", "mmm-yy", "h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss", "m/d/yy h:mm", "mm:ss", "[h]:mm:ss", "mmss.0"
    ].freeze

    # Excel accepts format codes of up to 255 characters. Longer codes are not applied: the
    # cost of formatting grows with the code, for every cell that uses it.
    MAX_FORMAT_CODE_LENGTH = 1024

    # Stands for a literal "%" while a date format code is converted to a strftime pattern.
    LITERAL_PERCENT = "\x01"
    # Stands for quoted or backslash-escaped literal text during date/elapsed format parsing.
    LITERAL_PLACEHOLDER = "\x02"
    private_constant :LITERAL_PERCENT, :LITERAL_PLACEHOLDER

    class << self
      # Formats a cell value according to an Excel format code string.
      #
      # @param value [Object, nil] The cell's raw or typed value.
      # @param format_code [String, nil] Excel format code pattern.
      # @param date1904 [Boolean] Whether the 1904 date system is active.
      # @return [String] Formatted string representation.
      # @api public
      #: (untyped value, ?String? format_code, ?date1904: bool) -> String
      def format(value, format_code = nil, date1904: false)
        return "" if value.nil?
        return value.code.to_s if value.respond_to?(:code)
        return value ? "TRUE" : "FALSE" if [true, false].include?(value)
        # Infinity and NaN, from values such as 1e999, have no date or digits to format.
        return value.to_s if value.is_a?(Float) && !value.finite?

        code = format_code.to_s.strip
        return default_format(value) if code.empty? || code.casecmp("general").zero? || code.length > MAX_FORMAT_CODE_LENGTH

        return format_datetime_or_elapsed(value, code, date1904: date1904) if value.is_a?(Date) || value.is_a?(DateTime) || value.is_a?(Time)

        if value.is_a?(Numeric) && date_format?(code)
          return value.negative? ? default_format(value) : format_elapsed_time(value.to_f, code) if elapsed_time_format?(code)

          dt = begin
            if value.is_a?(Float) && (value % 1).positive?
              Ooxml::Utils.serial_to_datetime(value, date1904: date1904)
            else
              Ooxml::Utils.serial_to_date(value.to_i, date1904: date1904)
            end
          rescue ArgumentError, RangeError
            # A serial number outside the dates Excel supports.
            nil
          end
          return dt ? format_datetime(dt, code) : default_format(value)
        end

        return format_number(value, code) if value.is_a?(Numeric)

        if code.include?("@")
          sections = split_sections(code)
          pattern = sections[3] || sections[0]
          pattern.gsub("@", value.to_s)
        else
          value.to_s
        end
      end

      # Resolves the format code string for a given style index from a styles definition hash.
      #
      # @deprecated Use {Elements::Styles#number_format} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil] 0-based style index in cellXfs.
      # @param styles [Hash, nil] Parsed styles hash.
      # @return [String, nil] Format code string, or nil if not found.
      # @api public
      #: (Integer? style_index, untyped styles) -> String?
      def format_code_for(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.format_code_for is deprecated and will be removed in 0.3.0; use Elements::Styles#number_format instead.")
        _format_code_for(style_index, styles)
      end

      # @api private
      #: (Integer? style_index, untyped styles) -> String?
      def _format_code_for(style_index, styles)
        return nil unless style_index && styles
        return styles.number_format(style_index) if styles.respond_to?(:number_format)

        cell_xfs = styles[:cell_xfs]
        return nil unless cell_xfs.is_a?(Array) && style_index < cell_xfs.size

        xf = cell_xfs[style_index]
        return nil unless xf.is_a?(Hash)

        num_fmt_id = xf[:num_fmt_id]
        if (num_fmt_id.nil? || num_fmt_id.zero?) && xf[:xf_id] && styles[:cell_style_xfs].is_a?(Array)
          parent_xf = styles[:cell_style_xfs][xf[:xf_id]]
          num_fmt_id = parent_xf[:num_fmt_id] if parent_xf.is_a?(Hash)
        end

        return nil unless num_fmt_id

        num_fmts = styles[:num_fmts] || {}
        num_fmts[num_fmt_id] || Ooxml::Utils::BUILTIN_NUM_FMT_CODES[num_fmt_id]
      end

      # Returns the classified format category for a format code string.
      #
      # @param format_code [String, nil] Format code string.
      # @return [Symbol, nil] :date, :datetime, :time, :number, :text, :general, or nil.
      # @api public
      #: (String? format_code) -> Symbol?
      def format_type(format_code)
        return nil if format_code.nil?

        code = format_code.to_s.strip
        return :general if code.empty? || code.casecmp("general").zero?
        return :text if code == "@"

        case code
        when "mm-dd-yy", "d-mmm-yy", "d-mmm", "mmm-yy", "yyyy\\-mm\\-dd", "yyyy-mm-dd", "m/d/yy", "m/d/yyyy"
          return :date
        when "m/d/yy h:mm", "m/d/yyyy h:mm", "yyyy\\-mm\\-dd\\ hh:mm:ss", "yyyy-mm-dd hh:mm:ss"
          return :datetime
        when "h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss", "mm:ss", "[h]:mm:ss", "mmss.0"
          return :time
        end

        stripped = code.gsub(/"[^"]*"/, "")
                       .gsub(/\\./, "")
                       .gsub(/\[(?!h\]|m\]|s\]|hh\]|mm\]|ss\])[^\]]*\]/i, "")

        has_date = stripped.match?(/[ydYD]/) || (stripped.match?(/[mM]/) && !stripped.match?(/[hsHS]/))
        has_time = stripped.match?(/[hsHS]/)

        if has_date && has_time
          :datetime
        elsif has_date
          :date
        elsif has_time
          :time
        elsif stripped.include?("@")
          :text
        else
          :number
        end
      end

      # Checks whether a format code string represents a date, datetime, or time pattern.
      #
      # @param format_code [String, nil]
      # @param num_fmt_id [Integer, nil]
      # @return [Boolean]
      #: (String? format_code, ?Integer? num_fmt_id) -> bool
      def date_format?(format_code, num_fmt_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[num_fmt_id] if (code.nil? || code.empty?) && num_fmt_id
        return false if code.nil? || code.empty?

        type = format_type(code)
        %i[date datetime time].include?(type)
      end

      # Checks whether a format code string represents a date-only pattern.
      #
      # @param format_code [String, nil]
      # @param num_fmt_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? num_fmt_id) -> bool
      def date_only_format?(format_code, num_fmt_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[num_fmt_id] if (code.nil? || code.empty?) && num_fmt_id
        return false if code.nil? || code.empty?

        format_type(code) == :date
      end

      # Checks whether a format code string represents a datetime pattern.
      #
      # @param format_code [String, nil]
      # @param num_fmt_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? num_fmt_id) -> bool
      def datetime_format?(format_code, num_fmt_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[num_fmt_id] if (code.nil? || code.empty?) && num_fmt_id
        return false if code.nil? || code.empty?

        format_type(code) == :datetime
      end

      # Checks whether a format code string represents a time-only pattern.
      #
      # @param format_code [String, nil]
      # @param num_fmt_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? num_fmt_id) -> bool
      def time_format?(format_code, num_fmt_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[num_fmt_id] if (code.nil? || code.empty?) && num_fmt_id
        return false if code.nil? || code.empty?

        format_type(code) == :time
      end

      # Returns the classified format category Symbol for a style index and styles definition.
      #
      # @deprecated Use {Elements::Styles#format_type} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil]
      # @param styles [untyped]
      # @return [Symbol, nil]
      # @api public
      #: (Integer? style_index, untyped styles) -> Symbol?
      def format_type_for(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.format_type_for is deprecated and will be removed in 0.3.0; use Elements::Styles#format_type instead.")
        _format_type_for(style_index, styles)
      end

      # @api private
      #: (Integer? style_index, untyped styles) -> Symbol?
      def _format_type_for(style_index, styles)
        return styles.format_type(style_index) if styles.respond_to?(:format_type)

        code = _format_code_for(style_index, styles)
        format_type(code)
      end

      # Checks whether a style index represents a date, datetime, or time format.
      #
      # @deprecated Use {Elements::Styles#date_format?} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil]
      # @param styles [untyped]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index, untyped styles) -> bool
      def date_format_for?(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.date_format_for? is deprecated and will be removed in 0.3.0; use Elements::Styles#date_format? instead.")
        return styles.date_format?(style_index) if styles.respond_to?(:date_format?)

        code = _format_code_for(style_index, styles)
        date_format?(code)
      end

      # Checks whether a style index represents a datetime format.
      #
      # @deprecated Use {Elements::Styles#datetime_format?} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil]
      # @param styles [untyped]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index, untyped styles) -> bool
      def datetime_format_for?(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.datetime_format_for? is deprecated and will be removed in 0.3.0; use Elements::Styles#datetime_format? instead.")
        return styles.datetime_format?(style_index) if styles.respond_to?(:datetime_format?)

        code = _format_code_for(style_index, styles)
        datetime_format?(code)
      end

      # Checks whether a style index represents a time format.
      #
      # @deprecated Use {Elements::Styles#time_format?} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil]
      # @param styles [untyped]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index, untyped styles) -> bool
      def time_format_for?(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.time_format_for? is deprecated and will be removed in 0.3.0; use Elements::Styles#time_format? instead.")
        return styles.time_format?(style_index) if styles.respond_to?(:time_format?)

        code = _format_code_for(style_index, styles)
        time_format?(code)
      end

      # Checks whether a style index represents a date-only format.
      #
      # @deprecated Use {Elements::Styles#date_only_format?} instead. Removed in 0.3.0.
      # @param style_index [Integer, nil]
      # @param styles [untyped]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index, untyped styles) -> bool
      def date_only_format_for?(style_index, styles)
        Deprecation.warn("Xlsxrb::NumberFormatter.date_only_format_for? is deprecated and will be removed in 0.3.0; use Elements::Styles#date_only_format? instead.")
        return styles.date_only_format?(style_index) if styles.respond_to?(:date_only_format?)

        code = _format_code_for(style_index, styles)
        date_only_format?(code)
      end

      private

      def default_format(value)
        if value.is_a?(Float) && value.finite?
          value == value.to_i ? value.to_i.to_s : value.to_s
        else
          value.to_s
        end
      end

      def split_sections(code)
        sections = []
        current = String.new(encoding: code.encoding)
        in_quotes = false
        code.each_char do |ch|
          if ch == "\""
            in_quotes = !in_quotes
            current << ch
          elsif ch == ";" && !in_quotes
            sections << current
            current = String.new(encoding: code.encoding)
          else
            current << ch
          end
        end
        sections << current
      end

      def format_number(value, code)
        sections = split_sections(code)
        if sections.size == 1
          pattern = sections[0]
          is_negative = value.negative?
          num = value.abs
        elsif sections.size >= 2
          if value.negative?
            pattern = sections[1]
            is_negative = false
            num = value.abs
          elsif value.zero? && sections.size >= 3
            pattern = sections[2]
            is_negative = false
            num = 0
          else
            pattern = sections[0]
            is_negative = false
            num = value
          end
        end

        return (is_negative ? "-#{num}" : num.to_s) if pattern == "@"

        format_single_number(num, pattern, is_negative)
      end

      def format_single_number(num, pattern, is_neg)
        clean = pattern.strip
        prefix = ""
        suffix = ""

        if clean =~ /\A\\-/ || clean =~ /\A-/
          prefix = "-"
          clean = clean.sub(/\A\\-/, "").sub(/\A-/, "")
        end

        clean = clean.gsub(/_[-_()€$]/, "").gsub(/\* */, "").gsub("\\ ", "").gsub(/"[^"]*"/, "").strip if clean.include?("_-") || clean.include?("*-") || clean.include?("* ")

        case clean
        when /\A(\[Red\])?\((.*)\)\z/
          prefix = "#{::Regexp.last_match(1)}("
          suffix = ")"
          clean = ::Regexp.last_match(2)
        when /\A"([^"]+)"(.*)\z/, /\A\[\$([^\]-]+)[^\]]*\]\s*(.*)\z/, /\A([$€£¥])(.*)\z/
          prefix = ::Regexp.last_match(1)
          clean = ::Regexp.last_match(2)
        end

        if clean =~ /0\.0+E\+00/i
          dec = clean[/0\.(0+)E/i, 1].size
          formatted = Kernel.format("%.#{dec}E", num)
          return "#{prefix}#{formatted}#{suffix}"
        elsif clean =~ /##0\.0+E\+0/i
          dec = clean[/##0\.(0+)E/i, 1].size
          formatted = Kernel.format("%.#{dec}E", num)
          return "#{prefix}#{formatted}#{suffix}"
        end

        if clean.end_with?("%")
          clean = clean.sub(/%+\z/, "")
          suffix = "%#{suffix}"
          num = num.to_f * 100
        end

        if clean =~ /\A(0+)\z/
          zeros = ::Regexp.last_match(1).size
          formatted = Kernel.format("%0#{zeros}d", num.round)
          return "#{"-" if is_neg}#{prefix}#{formatted}#{suffix}"
        end

        decimals = 0
        decimals = ::Regexp.last_match(1).size if clean =~ /\.(0+)/

        has_commas = clean.include?(",")

        str = Kernel.format("%.#{decimals}f", num)
        if has_commas
          parts = str.split(".")
          parts[0] = parts[0].reverse.gsub(/(\d{3})(?=\d)/, "\\1,").reverse
          str = parts.join(".")
        end

        "#{"-" if is_neg}#{prefix}#{str}#{suffix}"
      end

      def format_datetime_or_elapsed(value, format_code, date1904: false)
        if elapsed_time_format?(format_code)
          serial = if value.is_a?(DateTime) || value.is_a?(Time)
                     Ooxml::Utils.datetime_to_serial(value, date1904: date1904)
                   else
                     Ooxml::Utils.date_to_serial(value, date1904: date1904)
                   end
          return format_elapsed_time(serial.to_f, format_code)
        end

        format_datetime(value, format_code)
      rescue ArgumentError, RangeError
        format_datetime(value, format_code)
      end

      def format_datetime(datetime, format_code)
        strftime_pattern = excel_to_strftime(format_code)
        datetime.strftime(strftime_pattern)
      rescue StandardError
        datetime.strftime("%Y-%m-%d %H:%M:%S")
      end

      def extract_date_literals(format_code)
        raw = (split_sections(format_code).first || format_code).delete(LITERAL_PERCENT + LITERAL_PLACEHOLDER)
        literals = []
        code = raw.gsub(/"([^"]*)"|\\(.)/) do
          literals << (Regexp.last_match(1) || Regexp.last_match(2))
          LITERAL_PLACEHOLDER
        end
        code.gsub!(/\[(?!(?:h+|m+|s+)\])[^\]]*\]/i, "")
        [code, literals]
      end

      def elapsed_time_format?(format_code)
        extract_date_literals(format_code).first.match?(/\[(?:h+|m+|s+)\]/i)
      end

      def format_elapsed_time(serial, format_code)
        code, literals = extract_date_literals(format_code)
        frac_match = code.match(/\.0+(?!\d)/)
        frac_digits = frac_match ? (frac_match[0].length - 1).clamp(0, 3) : 0
        scale = 10**frac_digits
        total_scaled = (serial * 86_400.0 * scale).round
        whole_seconds, frac_part = total_scaled.divmod(scale)

        case code
        when /\[h+\]/i
          total_hours, rem_after_hours = whole_seconds.divmod(3_600)
          rem_minutes, rem_seconds = rem_after_hours.divmod(60)
          code.gsub!(/\[h+\]/i) { |tok| Kernel.format("%0#{tok.length - 2}d", total_hours) }
          code.gsub!(/mm/i) { Kernel.format("%02d", rem_minutes) }
          code.gsub!(/m/i) { rem_minutes.to_s }
          code.gsub!(/ss/i) { Kernel.format("%02d", rem_seconds) }
          code.gsub!(/s/i) { rem_seconds.to_s }
        when /\[m+\]/i
          total_minutes, rem_seconds = whole_seconds.divmod(60)
          code.gsub!(/\[m+\]/i) { |tok| Kernel.format("%0#{tok.length - 2}d", total_minutes) }
          code.gsub!(/ss/i) { Kernel.format("%02d", rem_seconds) }
          code.gsub!(/s/i) { rem_seconds.to_s }
        when /\[s+\]/i
          code.gsub!(/\[s+\]/i) { |tok| Kernel.format("%0#{tok.length - 2}d", whole_seconds) }
        end

        code.sub!(/\.0+/, ".#{Kernel.format("%0#{frac_digits}d", frac_part)}") if frac_digits.positive?
        code.gsub!(LITERAL_PLACEHOLDER) { literals.shift.to_s }
        code
      end

      def excel_to_strftime(format_code)
        # A "%" in the format code is literal text. Left as is, it would be read by strftime
        # as a directive, and "%999999d" asks for a field of 999,999 characters.
        code, literals = extract_date_literals(format_code)
        code.gsub!("%", LITERAL_PERCENT)

        code.gsub!(%r{am/pm}i, "%p")
        code.gsub!(%r{a/p}i, "%p")

        code.gsub!(/(h+[:\s#{LITERAL_PLACEHOLDER}]+)(mm)/i, "\\1%M")
        code.gsub!(/(h+[:\s#{LITERAL_PLACEHOLDER}]+)(m)(?!%)/i, "\\1%-M")
        code.gsub!(/(mm)([:\s#{LITERAL_PLACEHOLDER}]*s+)/i, "%M\\2")
        code.gsub!(/(?<!%)(m)([:\s#{LITERAL_PLACEHOLDER}]*s+)/i, "%-M\\2")

        code.gsub!(/ss/i, "%S")
        code.gsub!(/(?<!%)(?<!%-)s/i, "%-S")

        code.gsub!("000", "%3N")
        code.gsub!("00", "%2N")
        code.gsub!("0", "%1N")

        code.gsub!(/mmmm/i, "%B")
        code.gsub!(/mmm/i, "%^b")
        code.gsub!(/mm/i, "%m")
        code.gsub!(/(?<!%)(?<!%-)(?<![a-zA-Z])m(?![a-zA-Z])/i, "%-m")

        if code.include?("%p")
          code.gsub!(/hh/i, "%I")
          code.gsub!(/(?<!%)h/i, "%-l")
        else
          code.gsub!(/hh/i, "%H")
          code.gsub!(/(?<!%)h/i, "%-k")
        end

        code.gsub!(/dddd/i, "%A")
        code.gsub!(/ddd/i, "%^a")
        code.gsub!(/dd/i, "%d")
        code.gsub!(/(?<!%)d/i, "%-d")

        code.gsub!(/yyyy/i, "%Y")
        code.gsub!(/yy/i, "%y")

        code.gsub!(LITERAL_PLACEHOLDER) { literals.shift.to_s.gsub("%", "%%") }
        code.gsub!(LITERAL_PERCENT, "%%")

        code
      end
    end
  end
end
