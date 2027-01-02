# frozen_string_literal: true

# rbs_inline: enabled

require "date"
require "securerandom"
require "openssl"

module Xlsxrb
  module Ooxml
    # OOXML-specific utility methods and constants.
    module Utils
      # @rbs!
      #   interface _DateTime
      #     def to_date: () -> Date
      #     def hour: () -> Integer
      #     def min: () -> Integer
      #     def sec: () -> Integer
      #   end

      # Excel 1900 date system epoch.
      EPOCH_1900 = Date.new(1899, 12, 31).freeze # serial 1 = Jan 1, 1900
      EPOCH_1900_JD = EPOCH_1900.jd #: Integer

      # Excel 1904 date system epoch.
      EPOCH_1904 = Date.new(1904, 1, 1).freeze # serial 0 = Jan 1, 1904
      EPOCH_1904_JD = EPOCH_1904.jd #: Integer

      # Maximum date supported by Excel date systems.
      MAX_DATE = Date.new(9999, 12, 31).freeze
      MAX_DATE_JD = MAX_DATE.jd #: Integer

      # Maximum serial values supported by Excel date systems (corresponding to 9999-12-31).
      MAX_SERIAL_1900 = 2_958_465
      MAX_SERIAL_1904 = 2_957_003

      # The formats that Chinese, Japanese, and Korean Excel has for dates and times under these numbers.
      # Each language shows another one, such as the year of an era, so they are read here as the
      # formats 14, 20, and 21, which other languages use in their place.
      EAST_ASIAN_DATE_FMT_CODES = { **[*27..36, *50..58].to_h { |id| [id, "mm-dd-yy"] }, 32 => "h:mm", 33 => "h:mm:ss" }.freeze
      private_constant :EAST_ASIAN_DATE_FMT_CODES

      # Built-in number format codes defined by SpreadsheetML.
      BUILTIN_NUM_FMT_CODES = {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => '"$"#,##0_);\\("$"#,##0\\)',
        6 => '"$"#,##0_);[Red]\\("$"#,##0\\)',
        7 => '"$"#,##0.00_);\\("$"#,##0.00\\)',
        8 => '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        **EAST_ASIAN_DATE_FMT_CODES,
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        41 => '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
        42 => '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
        43 => '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
        44 => '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@"
      }.freeze

      # Built-in numFmtIds that represent date/time formats.
      BUILTIN_DATE_FMT_IDS = [14, 15, 16, 17, 18, 19, 20, 21, 22, *EAST_ASIAN_DATE_FMT_CODES.keys].freeze

      # Default date format code used by Writer for Date cells.
      DEFAULT_DATE_FORMAT = "yyyy\\-mm\\-dd"

      # Default date-time format code used by Writer for Time cells.
      DEFAULT_DATETIME_FORMAT = "yyyy\\-mm\\-dd\\ hh:mm:ss"

      # First bytes of the four-byte UTF-8 sequences, which encode the characters outside
      # the Basic Multilingual Plane: two UTF-16 code units each.
      SUPPLEMENTARY_LEAD_BYTES = [0xF0, 0x2D, 0xF4].pack("C*").freeze # "\xF0-\xF4", a range for String#count
      private_constant :SUPPLEMENTARY_LEAD_BYTES

      class << self
        # The length of UTF-8 text in UTF-16 code units, the unit Excel counts its text
        # limits in (ADR 0011): one per character, and one more for each character outside
        # the Basic Multilingual Plane, such as an emoji.
        #: (String text) -> Integer
        def utf16_length(text)
          text.length + text.b.count(SUPPLEMENTARY_LEAD_BYTES)
        end

        # Returns a text as Excel writes it in an attribute, with _x000a_ for each line break. It does not open
        # a file where the name of a table column has the line break of the header cell.
        #: (untyped text) -> String
        def file_line_breaks(text)
          text.to_s.gsub(/\r\n|\r|\n/, "_x000a_")
        end

        # Returns the text that {file_line_breaks} made.
        #: (String? text) -> String?
        def read_line_breaks(text)
          text&.gsub(/_x000a_/i, "\n")
        end

        # Returns the bytes of +password+ that its hash or its key is made from.
        #: (String password) -> String
        def password_bytes(password)
          utf8_text(password).encode(Encoding::UTF_16LE).b
        rescue EncodingError
          # The error of Ruby shows a byte of the password.
          raise ArgumentError, "the password has bytes that are no characters in #{password.encoding}", cause: nil
        end

        # Returns +text+ in UTF-8, the encoding of the parts of a file. Binary text is taken as
        # UTF-8, as text read from a file or a socket often is, and text of any other encoding
        # is converted.
        # Raises EncodingError if a character of the text has no counterpart in Unicode.
        #: (String text) -> String
        def utf8_text(text)
          case text.encoding
          when Encoding::UTF_8, Encoding::US_ASCII then text
          when Encoding::BINARY then text.dup.force_encoding(Encoding::UTF_8)
          else text.encode(Encoding::UTF_8)
          end
        end

        # Rejects +text+, which has characters of +pattern+, which XML cannot hold.
        # @raise [ArgumentError] Always.
        #: (String text, Regexp pattern) -> bot
        def reject_characters(text, pattern)
          raise ArgumentError, "The text #{text[0, 60].inspect} has #{text.scan(pattern).uniq.first(5).map { |char| format("U+%04X", char.ord) }.join(", ")}, which XML cannot hold; leave it out"
        end

        # Checks whether a serial number is a valid Excel date within the supported range.
        #: (untyped serial, ?date1904: bool) -> bool
        def valid_excel_date?(serial, date1904: false)
          # A Complex is Numeric and has no order.
          return false unless serial.is_a?(Numeric) && serial.real?

          max_serial = date1904 ? MAX_SERIAL_1904 : MAX_SERIAL_1900
          serial >= 0 && serial < max_serial + 1
        end

        # Raises ArgumentError if the day of +time+, a Date or a Time, is one that no workbook holds.
        #: (untyped time) -> void
        def check_date!(time)
          year = time.year
          date_to_serial(Date.new(year, time.month, time.day)) unless year.between?(1900, 9999)
        end

        # Converts a Date to an Excel serial number (1900 or 1904 system).
        #: (Date date, ?date1904: bool) -> Integer
        def date_to_serial(date, date1904: false)
          julian_day_to_serial(date.jd, date1904)
        end

        # Converts a Julian day number to an Excel serial number. Two Integers are compared in a fraction of
        # the time that two Dates take.
        #: (Integer day, bool date1904) -> Integer
        def julian_day_to_serial(day, date1904)
          if date1904
            raise ArgumentError, "Date is before the 1904 date system epoch (1904-01-01)" if day < EPOCH_1904_JD
            raise ArgumentError, "Date exceeds the maximum supported date (9999-12-31)" if day > MAX_DATE_JD

            day - EPOCH_1904_JD
          else
            raise ArgumentError, "Date is before the 1900 date system epoch (1899-12-31)" if day < EPOCH_1900_JD
            raise ArgumentError, "Date exceeds the maximum supported date (9999-12-31)" if day > MAX_DATE_JD

            serial = day - EPOCH_1900_JD
            # Lotus 1-2-3 bug: serial 60 = Feb 29, 1900 (doesn't exist).
            # Dates on or after Mar 1, 1900 (raw serial >= 60) need +1.
            serial += 1 if serial >= 60
            serial
          end
        end

        # Returns the Julian day number of a day of the Gregorian calendar, as Date#jd does, without a Date.
        # The years are counted from March on, so that a leap day is the last day of its year.
        #: (Integer year, Integer month, Integer day) -> Integer
        def julian_day(year, month, day)
          months = (year * 12) + month - 3
          year = months / 12
          # The five months from March on have 153 days, and so have the next five.
          days = ((153 * (months % 12)) + 2) / 5
          (365 * year) + (year / 4) - (year / 100) + (year / 400) + days + day + 1_721_119
        end

        # Converts an Excel serial number (1900 or 1904 system) to a Date.
        #: (Numeric serial, ?date1904: bool) -> Date
        def serial_to_date(serial, date1904: false)
          max_serial = date1904 ? MAX_SERIAL_1904 : MAX_SERIAL_1900
          raise ArgumentError, "Excel serial date cannot be NaN" if serial.respond_to?(:nan?) && serial.nan?
          raise ArgumentError, "Excel serial date must be non-negative" if serial.negative?
          raise ArgumentError, "Excel serial date exceeds maximum supported date (9999-12-31)" if serial >= max_serial + 1

          days = serial.div(1)
          # Adjust for Lotus 1-2-3 bug.
          days -= 1 if !date1904 && days > 60
          ((date1904 ? EPOCH_1904 : EPOCH_1900) + days).freeze
        end

        # Converts a Time or DateTime to a fractional Excel serial number (1900 or 1904 system), to the
        # millisecond, which is what Excel shows and what the digits of the number hold.
        #: (Time | _DateTime time, ?date1904: bool) -> Float
        def datetime_to_serial(time, date1904: false)
          # A time of another library can have no to_date.
          day_serial = julian_day_to_serial(julian_day(time.year, time.month, time.day), date1904)
          milliseconds = (((time.hour * 3600) + (time.min * 60) + time.sec) * 1000) + second_milliseconds(time)
          day_serial + milliseconds.fdiv(86_400_000)
        end

        # Returns the milliseconds of the second of a time. One of another library can have none. The nanoseconds
        # are an Integer, and the fraction of a Time is a Rational, which took a third of the time of a cell.
        #: (untyped time) -> Integer
        def second_milliseconds(time)
          return (time.nsec + 500_000) / 1_000_000 if time.respond_to?(:nsec)
          return (time.subsec * 1000).round if time.respond_to?(:subsec)

          time.respond_to?(:sec_fraction) ? (time.sec_fraction * 1000).round : 0
        end

        # Returns the distance of a split, which a file has in twentieths of a point, in points. The digits of
        # the numbers are taken here and in {split_twips}, so that 33.3 points are read as 33.3.
        #: (String? text) -> Float
        def split_points(text)
          (text.to_f.to_s.to_r / 20).to_f
        end

        # Returns the text that a file has for the distance of a split in points.
        #: (Numeric points) -> String
        def split_twips(points)
          (points.to_s.to_r * 20).to_f.to_s.delete_suffix(".0")
        end

        # Returns the text that the properties of a workbook have for a time, in UTC. It has the fraction of a second to
        # seven digits, as the applications that write one do, and none for a whole second.
        #: (untyped time) -> untyped
        def property_time(time)
          return time unless time.respond_to?(:iso8601)
          return time.iso8601 unless time.respond_to?(:getutc)

          time.getutc.iso8601(7).sub(/\.?0+Z\z/, "Z")
        end

        # Converts a fractional Excel serial number to a Time (1900 or 1904 system, UTC), to the millisecond.
        # Excel serial numbers carry no timezone metadata; returned Time objects are in UTC.
        #: (Numeric serial, ?date1904: bool) -> Time
        def serial_to_datetime(serial, date1904: false)
          raise ArgumentError, "Excel serial date must be finite" unless serial.finite?

          int_part, frac = serial.divmod(1)
          date = serial_to_date(int_part, date1904: date1904)
          minutes, milliseconds = (frac * 86_400_000).round.divmod(60_000)
          hours, minutes = minutes.divmod(60)
          Time.utc(date.year, date.month, date.day, hours, minutes, milliseconds.quo(1000)).freeze
        end

        # Hashes a plain-text password for use with sheet/workbook protection.
        # Returns { algorithm_name:, hash_value:, salt_value:, spin_count: }.
        # Algorithm per ECMA-376 Part 4 §2.4.2.24.
        def hash_password(password, algorithm: "SHA-512", salt: nil, spin_count: 100_000)
          raise ArgumentError, "password must be a String" unless password.is_a?(String)
          raise ArgumentError, "spin_count must be a positive Integer" unless spin_count.is_a?(Integer) && spin_count.positive?

          salt_bytes = (salt || SecureRandom.random_bytes(16)).b
          # OOXML sheet/workbook protection hashing uses UTF-16LE password bytes.
          password_bytes = password_bytes(password)

          digest_name = algorithm.tr("-", "")
          hash = OpenSSL::Digest.digest(digest_name, salt_bytes + password_bytes)

          spin_count.times do |i|
            iteration_bytes = [i].pack("V") # little-endian uint32
            hash = OpenSSL::Digest.digest(digest_name, hash + iteration_bytes)
          end

          {
            algorithm_name: algorithm,
            hash_value: [hash].pack("m0"),
            salt_value: [salt_bytes].pack("m0"),
            spin_count: spin_count
          }
        end

        # Returns whether the text of a flag in a file is true, which a file writes as "1" or "true".
        #: (String? text) -> bool
        def true_text?(text) = %w[1 true].include?(text)

        # Returns whether the text of a flag in a file is false, which a file writes as "0" or "false".
        #: (String? text) -> bool
        def false_text?(text) = %w[0 false].include?(text)

        # Converts a boolean to "1" or "0" for OOXML schema compliance.
        # Returns non-boolean values as-is.
        #: (untyped value) -> untyped
        def booleanize(value)
          case value
          when true then "1"
          when false then "0"
          else value
          end
        end

        # Returns true when an element whose name starts with +name+ may be in +xml+, with or without
        # a namespace prefix (+<cols>+ or +<x:cols>+). It is a check before the XML is parsed.
        #
        #: (String xml, String name) -> bool
        def element?(xml, name)
          xml.include?("<#{name}") || xml.include?(":#{name}")
        end

        # Returns the zoom percentage when it falls within Excel's valid 10..400 range, or nil.
        # Third-party generators (e.g. caxlsx) sometimes emit "0" as a placeholder default,
        # which Open XML schema validation rejects (MinInclusive 10).
        #: (untyped value) -> Integer?
        def valid_zoom_scale(value)
          n = value.to_i
          n if n.between?(10, 400)
        end

        # Returns the attributes of the element that holds +color+, in the order of the schema. A tint
        # changes a color of each kind, not only one of the theme.
        #: (Elements::Color | Hash[Symbol, untyped] color) -> Hash[Symbol, String]
        def color_attributes(color)
          held = color.to_h
          {
            auto: ("1" if held[:auto]), indexed: held[:indexed]&.to_s, rgb: held[:rgb]&.to_s&.delete_prefix("#"),
            theme: held[:theme]&.to_s, tint: held[:tint]&.to_s
          }.compact
        end

        # Returns the color that the attributes of an element hold, or nil if they hold none that is valid.
        #: (Hash[String, String?] attributes) -> Elements::Color?
        def read_color(attributes)
          rgb, theme, indexed = attributes.values_at("rgb", "theme", "indexed")
          tint = attributes["tint"]&.to_f
          if rgb
            Elements::Color.new(rgb: rgb, tint: tint)
          elsif theme
            Elements::Color.new(theme: theme.to_i, tint: tint)
          elsif indexed
            Elements::Color.new(indexed: indexed.to_i, tint: tint)
          elsif true_text?(attributes["auto"])
            Elements::Color.new(auto: true, tint: tint)
          end
        rescue ArgumentError
          nil
        end

        # Returns the RRGGBB text of a color of a drawing: of a:srgbClr as it is, of a:sysClr the color that
        # the system had when the file was saved, and of a:prstClr the one of the name, which is a CSS name
        # with dk, lt, and med for dark, light, and medium.
        #: (String name, Hash[String, String] attributes) -> String?
        def drawing_rgb(name, attributes)
          val = attributes["val"]
          case name
          when "srgbClr" then val
          when "sysClr" then attributes["lastClr"] || { "windowText" => "000000", "window" => "FFFFFF" }[val]
          when "prstClr"
            return "008000" if val == "green"

            css = val.to_s.sub(/\A(?:dk|lt|med)(?=[A-Z])/, "dk" => "dark", "lt" => "light", "med" => "medium").downcase
            StyleBuilder.named_color_rgb(css.to_sym)&.delete_prefix("FF")
          end
        end

        # Converts an attribute name to camelCase (or PascalCase) for OOXML attributes.
        #: (String | Symbol attr_name, ?capitalize_first: bool) -> String
        def camelize(attr_name, capitalize_first: false)
          str = attr_name.to_s
          return "" if str.empty?

          parts = str.split("_")
          if parts.empty?
            ""
          elsif parts.size == 1
            capitalize_first ? parts[0].sub(/\A\w/, &:upcase) : parts[0].sub(/\A\w/, &:downcase)
          else
            first = capitalize_first ? parts[0].capitalize : parts[0].sub(/\A\w/, &:downcase)
            rest = parts[1..].map(&:capitalize).join
            "#{first}#{rest}"
          end
        end
      end
    end
  end
end
