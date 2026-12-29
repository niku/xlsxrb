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

    # How many parsed format codes a fiber keeps.
    MAX_PARSED_CODES = 100
    private_constant :MAX_PARSED_CODES

    # What a format code is made of: quoted text, a character after a backslash, "_" (a space as wide as
    # the next character), or "*" (the next character fills the column), brackets, the names of
    # date parts, and single characters.
    TOKEN_RE = %r{"[^"]*"?|[\\_*].|\[[^\]]*\]|general|g/[^\x00-\x7F]+|am/pm|a/p|e[+-]|y+|m+|d+|h+|s+|g+|e+|a{3,}|.}im
    # A section applies to the numbers that a condition such as [>=100] names.
    CONDITION_RE = /\A\[(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)\]\z/
    ELAPSED_RE = /\A\[(h+|m+|s+)\]\z/i
    GENERAL_RE = /\A\s*(?:general\s*)?\z/i
    CURRENCY_RE = /\A\[\$([^\]-]+)/
    OPERATORS = { "<=" => :<=, ">=" => :>=, "<>" => :!=, "<" => :<, ">" => :>, "=" => :== }.freeze
    # A section of a format code: its elements, each a kind and its text, and its condition.
    Section = Struct.new(:elements, :operator, :limit)
    # The eras of the Japanese calendar, the latest first: the first day as digits (yyyymmdd), the names, and the year before the first.
    ERAS = [
      [20_190_501, "R", "令", "令和", 2018],
      [19_890_108, "H", "平", "平成", 1988],
      [19_261_225, "S", "昭", "昭和", 1925],
      [19_120_730, "T", "大", "大正", 1911],
      [18_680_125, "M", "明", "明治", 1867]
    ].map(&:freeze).freeze
    JAPANESE_WEEKDAYS = %w[日 月 火 水 木 金 土].freeze
    DAY_SECONDS = 86_400
    private_constant :TOKEN_RE, :CONDITION_RE, :ELAPSED_RE, :GENERAL_RE, :CURRENCY_RE, :OPERATORS, :Section, :ERAS, :JAPANESE_WEEKDAYS, :DAY_SECONDS

    class << self
      # Formats a cell value according to an Excel format code string, as the text that Excel shows in a
      # cell. The result has no spaces at its ends, which a format code uses to align a column, and
      # no color: +[Red]+ and the like are left out.
      #
      # It differs from Excel in these:
      #
      # - An Integer keeps all its digits, and so does a whole number in the General format, where Excel
      #   keeps 15 digits, and changes to an exponent from 12 digits in the General format.
      # - The names of months and weekdays are English (+mmm+, +ddd+), or Japanese (+aaa+, and the eras
      #   of +ggge+), whatever locale the format code names.
      # - The days of January and February 1900 are those of the calendar, and not of Excel, which has
      #   a February 29 in that year.
      # - A value that Excel fills the cell with "#" for, such as a negative date, is shown in the General
      #   format.
      #
      # @example
      #   Xlsxrb::NumberFormatter.format(-1234.5, "#,##0.00;[Red](#,##0.00)") #=> "(1,234.50)"
      #   Xlsxrb::NumberFormatter.format(1_234_567, '0.0,,"M"')              #=> "1.2M"
      #   Xlsxrb::NumberFormatter.format(45_292, "d-mmm-yy")                 #=> "1-Jan-24"
      #
      # @param value [Object, nil] The cell's raw or typed value.
      # @param format_code [String, Integer, nil] Excel format code pattern, or the number of a built-in format.
      # @param date1904 [Boolean] Whether the 1904 date system is active.
      # @return [String] Formatted string representation.
      # @api public
      #: (untyped value, ?(String | Integer)? format_code, ?date1904: bool) -> String
      def format(value, format_code = nil, date1904: false)
        return "" if value.nil?
        return value.code.to_s if value.respond_to?(:code)
        return value ? "TRUE" : "FALSE" if [true, false].include?(value)
        # Infinity and NaN, from values such as 1e999, have no date or digits to format.
        return value.to_s if value.is_a?(Float) && !value.finite?

        code = format_code.is_a?(String) ? format_code : given_code(format_code)
        return default_format(value) if code.length > MAX_FORMAT_CODE_LENGTH || code.match?(GENERAL_RE)

        sections, text_section = parsed_code(code)
        dated = value.is_a?(Date) || value.is_a?(Time)
        return format_text(value.to_s, text_section) unless dated || value.is_a?(Numeric)

        number = dated ? serial_number(value, date1904) : value
        section, unsigned = pick_section(sections, number || 1)
        return default_format(value) unless section

        text = if date_section?(section.elements)
                 format_date(value, number, section.elements, date1904)
               else
                 number ? format_number(number, section.elements, unsigned) : value.to_s
               end
        text.strip.encode(Encoding::UTF_8)
      end

      # The format code that is given in place of a String: the one of a built-in format for its number.
      #: (untyped code) -> String
      def given_code(code)
        builtin = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[code]
        return builtin if builtin

        DslHelpers.reject_value("The format of a value", "a format code or the number of a built-in format", code) unless code.nil? || code.is_a?(Symbol)
        code.to_s
      end
      private :given_code

      # The format code of a style index, from an {Elements::Styles} or a parsed styles Hash.
      #
      # @api private
      #: (Integer? style_index, untyped styles) -> String?
      def _format_code_for(style_index, styles)
        return nil unless style_index && styles
        return styles.number_format(style_index) if styles.respond_to?(:number_format)

        cell_formats = styles[:cell_formats]
        return nil unless cell_formats.is_a?(Array) && style_index < cell_formats.size

        xf = cell_formats[style_index]
        return nil unless xf.is_a?(Hash)

        number_format_id = xf[:number_format_id]
        if (number_format_id.nil? || number_format_id.zero?) && xf[:cell_style_format_id] && styles[:cell_style_formats].is_a?(Array)
          parent_xf = styles[:cell_style_formats][xf[:cell_style_format_id]]
          number_format_id = parent_xf[:number_format_id] if parent_xf.is_a?(Hash)
        end

        return nil unless number_format_id

        number_formats = styles[:number_formats] || {}
        number_formats[number_format_id] || Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format_id]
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

        # A backslash shows the character after it, an underscore leaves its width, and an asterisk repeats it.
        stripped = code.gsub(/"[^"]*"|[\\_*]./m, "")
                       .gsub(%r{General|G/[^\x00-\x7F]+}i, "")
                       .gsub(%r{am?/pm?}i, "h")
                       .gsub(/\[(?!h\]|m\]|s\]|hh\]|mm\]|ss\])[^\]]*\]/i, "")

        # The name of a weekday or the year of an era in Japanese, but not the exponent of a number.
        # Next to digits they are a text, as in 0 kg.
        digits = stripped.match?(/[0#?]/)
        has_date = stripped.match?(/[yd]/i) || (!digits && stripped.match?(/a{3}|g|e(?![+-])/i)) || (stripped.match?(/[mM]/) && !stripped.match?(/[hsHS]/))
        has_time = stripped.match?(/[hs]/i)

        if has_date && has_time
          :datetime
        elsif has_date
          :date
        elsif has_time
          :time
        elsif stripped.include?("@") && !digits
          :text
        else
          :number
        end
      end

      # Checks whether a format code string represents a date, datetime, or time pattern.
      #
      # @param format_code [String, nil]
      # @param number_format_id [Integer, nil]
      # @return [Boolean]
      #: (String? format_code, ?Integer? number_format_id) -> bool
      def date_format?(format_code, number_format_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format_id] if (code.nil? || code.empty?) && number_format_id
        return false if code.nil? || code.empty?

        type = format_type(code)
        %i[date datetime time].include?(type)
      end

      # Checks whether a format code string represents a date-only pattern.
      #
      # @param format_code [String, nil]
      # @param number_format_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? number_format_id) -> bool
      def date_only_format?(format_code, number_format_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format_id] if (code.nil? || code.empty?) && number_format_id
        return false if code.nil? || code.empty?

        format_type(code) == :date
      end

      # Checks whether a format code string represents a datetime pattern.
      #
      # @param format_code [String, nil]
      # @param number_format_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? number_format_id) -> bool
      def datetime_format?(format_code, number_format_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format_id] if (code.nil? || code.empty?) && number_format_id
        return false if code.nil? || code.empty?

        format_type(code) == :datetime
      end

      # Checks whether a format code string represents a time-only pattern.
      #
      # @param format_code [String, nil]
      # @param number_format_id [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (String? format_code, ?Integer? number_format_id) -> bool
      def time_format?(format_code, number_format_id = nil)
        code = format_code
        code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format_id] if (code.nil? || code.empty?) && number_format_id
        return false if code.nil? || code.empty?

        format_type(code) == :time
      end

      # The format category of a style index, from an {Elements::Styles} or a parsed styles Hash.
      #
      # @api private
      #: (Integer? style_index, untyped styles) -> Symbol?
      def _format_type_for(style_index, styles)
        return styles.format_type(style_index) if styles.respond_to?(:format_type)

        code = _format_code_for(style_index, styles)
        format_type(code)
      end

      private

      # The General format, whose numbers have up to 11 characters without the sign.
      def default_format(value)
        return value.to_s if value.is_a?(Integer) || !value.is_a?(Numeric)

        value = value.to_f
        number = value.abs
        return value.to_i.to_s if number < 1e16 && value == value.to_i

        digits = if number.round >= 100_000_000_000 || (number < 0.0001 && number.round(9) != number)
                   Kernel.format("%.5E", number).sub(/\.?0+E/, "E")
                 else
                   Kernel.format("%.*f", [10 - number.to_i.to_s.size, 0].max, number).sub(/(\.\d*?)0+\z/, "\\1").delete_suffix(".")
                 end
        value.negative? ? "-#{digits}" : digits
      end

      # Returns the sections of a format code for numbers, and the one for text or nil. A workbook has few
      # format codes for many cells, so each fiber keeps those it has parsed, up to MAX_PARSED_CODES.
      def parsed_code(code)
        parsed = Thread.current[:xlsxrb_parsed_format_codes] ||= {}
        parsed.fetch(code) do
          sections = parse_sections(code)
          text_section = sections.pop if sections.size > 3 || sections.last.elements.any? { |kind, _| kind.equal?(:value) }
          parsed.clear if parsed.size >= MAX_PARSED_CODES
          parsed[code] = [sections, text_section]
        end
      end

      # Returns the sections of a format code, up to the four that Excel reads.
      def parse_sections(code)
        sections = [Section.new([])]
        code.scan(TOKEN_RE) do |token|
          if token == ";"
            break if sections.size == 4

            sections << Section.new([])
          elsif (condition = CONDITION_RE.match(token))
            sections.last.operator = OPERATORS[condition[1]]
            sections.last.limit = condition[2].to_r
          elsif (element = parse_element(token))
            sections.last.elements << element
          end
        end
        sections
      end

      # Returns the kind and the text of an element, or nil for what is not shown, such as a color.
      def parse_element(token)
        case token[0]
        when "\"" then [:text, token.delete("\"")]
        when "\\" then [:text, token[1] || token]
        when "_" then [:space, " "]
        when "*" then nil
        when "[" then parse_brackets(token)
        when "0", "#", "?" then [:digit, token]
        when "." then [:point, token]
        when "," then [:comma, token]
        when "%" then [:percent, token]
        when "/" then [:slash, token]
        when "@" then [:value, token]
        else [parse_letters(token), token]
        end
      end

      def parse_brackets(token)
        if ELAPSED_RE.match?(token)
          [:elapsed, token[1..-2]]
        elsif (currency = CURRENCY_RE.match(token))
          [:text, currency[1]]
        elsif token == "["
          [:text, token]
        end
      end

      def parse_letters(token)
        case token
        # Excel in Japanese, Chinese, and Korean writes General as G/ and a word.
        when %r{\A(?:general\z|g/)}i then :general
        when /\Ae[+-]\z/i then :exponent
        when /\A[ymdhs]/i, %r{\Aa(?:aa|m?/)}i then :date
        when /\A[ge]/i then :era
        else :text
        end
      end

      # Whether the elements show a date or a time. The letters of an era are text next to digits.
      def date_section?(elements)
        kinds = elements.map(&:first)
        kinds.intersect?(%i[date elapsed]) || (kinds.include?(:era) && !kinds.include?(:digit))
      end

      def format_text(text, section)
        return text unless section

        section.elements.map { |kind, shown| kind.equal?(:value) ? text : (shown unless kind.equal?(:space)) }.join
      end

      # Returns the section that applies to +number+, or nothing, and whether the section stands for negative
      # numbers, so that it shows the sign itself.
      def pick_section(sections, number)
        return if sections.empty?

        rules = section_rules(sections)
        index = rules.index { |operator, limit| operator.nil? || number.public_send(operator, limit) }
        return unless index

        operator, limit = rules[index]
        [sections[index], operator ? negative_only?(operator, limit) : negative_rest?(rules.first, index)]
      end

      # Returns the condition of each section: its own, or the one that its position stands for. The last one,
      # which has none, is the third section, if there is one.
      def section_rules(sections)
        first, second = sections
        return [[first.operator, first.limit]] if sections.size == 1

        implied = sections.size == 2 && !second.operator ? :>= : :>
        rules = [first.operator ? [first.operator, first.limit] : [implied, 0]]
        rules << (second.operator || sections.size == 2 ? [second.operator, second.limit] : [:<, 0])
        rules << [nil, nil]
      end

      def negative_only?(operator, limit)
        case operator
        when :< then limit <= 0
        when :<=, :== then limit.negative?
        else false
        end
      end

      # Whether a second section without a condition takes what the first one leaves of the negative numbers.
      def negative_rest?(rule, index)
        operator, limit = rule
        index == 1 && !%i[== !=].include?(operator) && limit <= 0
      end

      def format_number(value, elements, unsigned)
        number = exact_number(value)
        body, shown = if elements.any? { |kind, _| kind.equal?(:general) }
                        [general_text(value.abs, elements), number]
                      else
                        digits_text(number, elements)
                      end
        value.negative? && !unsigned && !shown.zero? ? "-#{body}" : body
      end

      # Returns the number without its sign as Excel holds it, with 15 digits, in decimal: 1.005 is less
      # than that as a Float, and would round down. An Integer keeps its digits.
      def exact_number(value)
        value.is_a?(Float) ? Kernel.format("%.14e", value.abs).to_r : value.abs.to_r
      end

      def general_text(value, elements)
        elements.map { |kind, text| kind.equal?(:general) ? default_format(value) : text }.join
      end

      # Returns the text of the elements for +number+, and the number as it is shown, after rounding.
      def digits_text(number, elements)
        elements, scale, thousands = scale_elements(elements)
        number *= scale
        slash = fraction_index(elements)
        return fraction_text(number, elements, slash, thousands) if slash

        exponent = elements.index { |kind, _| kind.equal?(:exponent) }
        return exponent_text(number, elements, exponent, thousands) if exponent

        decimal_text(number, elements, thousands)
      end

      # Returns the elements without their commas, what the percent signs and the commas after the last
      # digit multiply the number by, and whether a comma between digits asks for separators.
      def scale_elements(elements)
        scale = 100r**elements.count { |kind, _| kind.equal?(:percent) }
        thousands = false
        kept = elements.each_with_index.filter_map do |element, index|
          next element unless element.first.equal?(:comma)

          if elements.first(index).any? { |kind, _| kind.equal?(:digit) }
            following = elements.drop(index + 1).find { |kind, _| %i[digit point].include?(kind) }
            following&.first.equal?(:digit) ? thousands = true : scale /= 1000
          end
          nil
        end
        [kept, scale, thousands]
      end

      def decimal_text(number, elements, thousands)
        point = elements.index { |kind, _| kind.equal?(:point) } || elements.size
        decimals = elements.drop(point).filter_map { |kind, text| text if kind.equal?(:digit) }
        shown = elements.any? { |kind, _| kind.equal?(:digit) } ? number.round(decimals.size) : number
        whole, rest = shown.divmod(1)
        whole = whole.zero? ? "" : whole.to_s
        before = elements.first(point)
        # Without a place for them, the digits of the whole number come before the point.
        before += [[:digit, "#"]] if point < elements.size && before.none? { |kind, _| kind.equal?(:digit) }
        [whole_text(whole, before, thousands) + decimals_text((rest * (10**decimals.size)).to_i.to_s.rjust(decimals.size, "0"), elements.drop(point), decimals), shown]
      end

      # Puts the digits of a whole number, from the last one, in the places that the elements have for them.
      # The first place takes all that are left.
      def whole_text(digits, elements, thousands)
        places = elements.count { |kind, _| kind.equal?(:digit) }
        digits = digits.rjust(places, "\0")
        left = digits.size
        elements.each_with_object(+"") do |(kind, text), shown|
          next shown << text unless kind.equal?(:digit)

          while left >= places
            left -= 1
            shown << place_text(digits[-left - 1], text, thousands ? left : 0)
          end
          places -= 1
        end
      end

      # Returns a digit, or what the place +text+ shows without one, and the separator after it. +left+ is how
      # many places there are to its right in a number with separators, and 0 in one without.
      def place_text(digit, text, left)
        shown = digit == "\0" ? { "0" => "0", "?" => " " }.fetch(text, "") : digit
        return shown if left.zero? || (left % 3).positive? || shown.empty?

        shown + (shown == " " ? " " : ",")
      end

      # Puts the decimals in their places. Zeros at the end show only in the places of a "0".
      def decimals_text(digits, elements, places)
        last = places.each_index.select { |index| places[index] == "0" || digits[index] != "0" }.last || -1
        position = -1
        elements.map do |kind, text|
          next text unless kind.equal?(:digit)

          position += 1
          next digits[position] if position <= last

          text == "?" ? " " : ""
        end.join
      end

      def exponent_text(number, elements, index, thousands)
        mantissa = elements.first(index)
        point = mantissa.index { |kind, _| kind.equal?(:point) } || index
        places = mantissa.first(point).count { |kind, _| kind.equal?(:digit) }
        decimals = mantissa.drop(point).count { |kind, _| kind.equal?(:digit) }
        exponent = number.zero? ? 0 : power_of_ten(number, places, decimals)
        shown = number / (10r**exponent)
        # Excel fills the places before the point of zero.
        mantissa = mantissa.first(point).map { |kind, text| [kind, kind.equal?(:digit) ? "0" : text] } + mantissa.drop(point) if number.zero?
        sign = exponent.negative? ? "-" : elements[index].last[1].delete("-")
        text = decimal_text(shown, mantissa, thousands).first + elements[index].last[0] + sign
        [text + whole_text(exponent.zero? ? "" : exponent.abs.to_s, elements.drop(index + 1), false), number]
      end

      # Returns the exponent that leaves up to +places+ digits before the point: a multiple of +places+.
      def power_of_ten(number, places, decimals)
        exponent = number.numerator.to_s.size - number.denominator.to_s.size
        exponent -= 1 if number < 10r**exponent
        step = [places, 1].max
        exponent -= exponent % step
        exponent += 1 if places.zero?
        rounded = (number / (10r**exponent)).round(decimals)
        rounded >= 10**places ? exponent + step : exponent
      end

      # Returns the index of the slash of a fraction, which is between the places of two numbers.
      def fraction_index(elements)
        elements.each_index.find do |index|
          elements[index].first.equal?(:slash) && index.positive? && elements[index - 1].first.equal?(:digit) && elements[index + 1]&.last&.match?(/\A[0-9#?]\z/)
        end
      end

      def fraction_text(number, elements, slash, thousands)
        numerator = elements.first(slash).reverse.take_while { |kind, _| kind.equal?(:digit) }.reverse
        denominator = elements.drop(slash + 1).take_while { |_, text| text.match?(/\A[0-9#?]\z/) }
        before = elements.first(slash - numerator.size)
        after = elements.drop(slash + 1 + denominator.size).map(&:last).join
        over, under = nearest_fraction(number, denominator.map(&:last).join)
        shown = Rational(over, under)
        whole_places = before.rindex { |kind, _| kind.equal?(:digit) }
        return [whole_text("", before, false) + ratio_text(over, under, numerator, denominator) + after, shown] unless whole_places

        whole, over = over.divmod(under)
        lead = before.first(whole_places + 1)
        between = before.drop(whole_places + 1).map(&:last).join
        if over.zero?
          blank = " " * (between.size + numerator.size + 1 + denominator.size)
          return [whole_text(whole.to_s, lead, thousands) + blank + after, shown]
        end
        [whole_text(whole.zero? ? "" : whole.to_s, lead, thousands) + between + ratio_text(over, under, numerator, denominator) + after, shown]
      end

      def ratio_text(over, under, numerator, denominator)
        under = under.to_s
        padding = denominator.drop(under.size).map(&:last)
        under = under.rjust(under.size + padding.count("0"), "0") + (" " * padding.count("?"))
        "#{whole_text(over.to_s, numerator, false)}/#{under}"
      end

      # Returns the numerator and the denominator of the fraction that Excel shows for +number+: over
      # the number that the format code has, or the last convergent of the continued fraction, in
      # floating point, whose denominator fits in the places.
      def nearest_fraction(number, places)
        return [(number * places.to_i).round, places.to_i] if places.match?(/[1-9]/)

        limit = 10**places.size
        rest = number.to_f
        over = 1
        under = previous_over = 0
        previous_under = 1
        loop do
          part = rest.floor
          following = (part * under) + previous_under
          break if following >= limit

          over, previous_over = [(part * over) + previous_over, over]
          previous_under = under
          under = following
          break if rest - part < 1e-9

          rest = 1 / (rest - part)
        end
        [over, under]
      end

      # Returns the serial number of a date or a time, or nil for one that Excel has none for.
      def serial_number(value, date1904)
        value.respond_to?(:hour) ? Ooxml::Utils.datetime_to_serial(value, date1904: date1904) : Ooxml::Utils.date_to_serial(value, date1904: date1904)
      rescue ArgumentError, RangeError
        nil
      end

      def format_date(value, serial, elements, date1904)
        scale = 10**fraction_digits(elements)
        date, units, days = split_date(value, serial, scale, date1904)
        return default_format(value) unless date

        seconds, fraction = units.divmod(scale)
        clock = { "h" => seconds / 3600, "m" => seconds / 60 % 60, "s" => seconds % 60 }
        date_text(elements, date, clock, (days * DAY_SECONDS) + seconds, Kernel.format("%0*d", scale.to_s.size - 1, fraction))
      end

      # Returns how many decimals the seconds have, up to the three that Excel shows.
      def fraction_digits(elements)
        after_point = elements.drop_while { |kind, _| !kind.equal?(:point) }.drop(1)
        [after_point.take_while { |element| element == [:digit, "0"] }.size, 3].min
      end

      # Returns the date of a value, the time of day in seconds times +scale+, rounded as Excel does, and the
      # days of the serial number. It is nil for a number that is outside the dates of Excel.
      def split_date(value, serial, scale, date1904)
        if value.is_a?(Numeric)
          days, units = (value * DAY_SECONDS * scale).round.divmod(DAY_SECONDS * scale)
          [Ooxml::Utils.serial_to_date(days, date1904: date1904), units, days]
        elsif value.respond_to?(:hour)
          fraction = value.is_a?(Time) ? value.subsec : value.sec_fraction
          days, units = (((value.hour * 3600) + (value.min * 60) + value.sec + fraction) * scale).round.divmod(DAY_SECONDS * scale)
          [value.to_date + days, units, serial.to_i + days]
        else
          [value, 0, serial.to_i]
        end
      rescue ArgumentError, RangeError
        nil
      end

      def date_text(elements, date, clock, elapsed, fraction)
        half_day = elements.any? { |_, text| text.match?(%r{\Aa(?:m/pm|/p)\z}i) }
        minutes = minute_indices(elements)
        after_point = false
        elements.each_with_index.map do |(kind, text), index|
          digit = after_point && kind.equal?(:digit) && text == "0"
          after_point = kind.equal?(:point) || digit
          next fraction.slice!(0) || "0" if digit

          case kind
          when :elapsed then padded(elapsed / { "h" => 3600, "m" => 60, "s" => 1 }.fetch(text[0].downcase), text)
          when :era, :exponent then era_text(date, text)
          when :date then minutes.include?(index) ? padded(clock["m"], text) : date_part(date, clock, text, half_day)
          else text
          end
        end.join
      end

      # Returns the indices of the "m" and "mm" that are minutes: the first after an hour, or after seconds without
      # minutes, and the one before seconds.
      def minute_indices(elements)
        parts = elements.each_index.select { |index| %i[date elapsed].include?(elements[index].first) }
        waiting = found = false
        parts.each_with_index.filter_map do |index, position|
          case elements[index].last
          when /\Ah/i then waiting = true
          when /\As/i then waiting ||= !found
          when /\Amm?\z/i
            following = parts[position + 1]
            next unless elements[index].first.equal?(:date) && (waiting || (following && elements[following].last.match?(/\As/i)))

            waiting = false
            found = true
            next index
          end
          nil
        end
      end

      def padded(number, text)
        number.to_s.rjust(text.size, "0")
      end

      def date_part(date, clock, text, half_day)
        case text[0].downcase
        when "y" then text.size > 2 ? padded(date.year, "yyyy") : padded(date.year % 100, "yy")
        when "m" then name_part(date.month, text, Date::ABBR_MONTHNAMES[date.month], Date::MONTHNAMES[date.month])
        when "d" then name_part(date.day, text, Date::ABBR_DAYNAMES[date.wday], Date::DAYNAMES[date.wday])
        when "h" then padded(half_day ? ((clock["h"] - 1) % 12) + 1 : clock["h"], text[0, 2])
        when "s" then padded(clock["s"], text[0, 2])
        else day_part(date, clock, text)
        end
      end

      def name_part(number, text, short, long)
        case text.size
        when 1, 2 then padded(number, text)
        when 3 then short
        when 5 then text.start_with?("m", "M") ? long[0] : long
        else long
        end
      end

      # Returns the half of the day, as AM/PM and A/P are written, or the weekday in Japanese.
      def day_part(date, clock, text)
        if text.include?("/")
          text.split("/")[clock["h"] / 12]
        else
          JAPANESE_WEEKDAYS[date.wday] + (text.size > 3 ? "曜日" : "")
        end
      end

      def era_text(date, text)
        day = (date.year * 10_000) + (date.month * 100) + date.day
        era = ERAS.find { |first, *| day >= first } || ERAS.last
        return era[[text.size, 3].min] if text.match?(/\Ag/i)

        padded(date.year - era.last, text[/e+/i]) + text.delete("Ee")
      end
    end
  end
end
