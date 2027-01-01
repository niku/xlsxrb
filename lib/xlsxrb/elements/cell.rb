# frozen_string_literal: true

# rbs_inline: enabled

require_relative "types"

module Xlsxrb
  module Elements
    # Represents a single cell in a worksheet.
    # All row and column indices are 0-based.
    #
    # @example Access cell properties
    #   cell = sheet["A1"]
    #   cell.value       # raw value
    #   cell.ref         # "A1"
    #   cell.to_i        # integer value
    #   cell.to_date     # Date value
    #
    # @api public
    class Cell
      ALLOWED_KEYWORDS = %i[
        row_index column_index value formula style_index unmapped_data
        errors hyperlink comment raw_value number_format date1904 threaded_comments
      ].freeze
      OPEN_KEYWORDS = false
      KEY_ALIASES = { format_code: :number_format }.freeze
      private_constant :KEY_ALIASES
      REMOVED_KEYWORDS = { style: "give the Integer index of a style in the styles of the workbook as :style_index" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS
      private_constant :ALLOWED_KEYWORDS, :OPEN_KEYWORDS
      singleton_class.prepend(StrictKeywords)

      # 0-based row index of the cell.
      attr_reader :row_index #: Integer
      # 0-based column index of the cell.
      attr_reader :column_index #: Integer
      # Parsed value of the cell (String, Numeric, Boolean, RichText, CellError, or nil). A date or a time is its
      # serial number, also in a cell that was given a Date or a Time: {#typed_value} returns the Date or the Time.
      attr_reader :value #: untyped
      # Formula associated with the cell, or nil.
      attr_reader :formula #: Elements::Formula?
      # 0-based resolved style index in the workbook style table, or nil. A cell without one is written with the
      # style of its row or of its column. A cell that was read without one in a row or a column that has a style
      # is written without a style, as it was, and so is a cell made from it with {#with}.
      attr_reader :style_index #: Integer?
      # Preserved OpenXML attributes or elements not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Validation errors recorded for this cell.
      attr_reader :errors #: Array[Elements::ValidationError]
      # The hyperlink on this cell alone, or nil. A link on a range of cells is not on its cells: ask the
      # worksheet with {Elements::Worksheet#hyperlink}, which finds it for each cell of the range.
      attr_reader :hyperlink #: Elements::Hyperlink?
      # Legacy cell note comment associated with the cell, or nil.
      attr_reader :comment #: Elements::Comment?
      # The text a file stores for the cell value, or nil: the digits of a number or of a date
      # serial, "1" or "0" for a boolean, and the text of a string, whether the file keeps it
      # inline or in the shared strings.
      attr_reader :raw_value #: String?
      # Threaded comments attached to this cell.
      attr_reader :threaded_comments #: Array[Elements::ThreadedComment]

      # @param row_index [Integer] 0-based row index. It and +column_index+ are not checked here, for speed: nil
      #   raises ArgumentError when the workbook is written, and {Workbook#errors} reports it.
      # @param column_index [Integer] 0-based column index.
      # @param value [Object, nil] The cell's value. A Date or a Time is held as its serial number in the date
      #   system of +date1904+, with a date format if there is no +number_format+.
      # @param formula [Elements::Formula, nil] Optional formula.
      # @param style_index [Integer, nil] 0-based style index.
      # @param unmapped_data [Hash] Additional metadata.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      # @param hyperlink [Elements::Hyperlink, Hash, String, nil] Optional hyperlink metadata or URL.
      # @param comment [Elements::Comment, Hash, String, nil] Optional cell comment or note.
      # @param raw_value [String, nil] Optional unparsed raw string value.
      # @param number_format [String, nil] Optional OpenXML number/date format code.
      # @param date1904 [Boolean, nil] Whether +value+ counts from the first day of the 1904 date system. A date of a
      #   cell that says so is written in the date system of its workbook, whichever that is.
      # @param threaded_comments [Array<Elements::ThreadedComment, Hash>, nil] Optional threaded comments.
      #: (row_index: untyped, column_index: untyped, ?value: untyped, ?formula: (Elements::Formula | String | Hash[Symbol, untyped])?, ?style_index: Integer?, ?unmapped_data: Hash[untyped, untyped]?, ?errors: Array[Elements::ValidationError | String]?, ?hyperlink: (Elements::Hyperlink | Hash[Symbol, untyped] | String)?, ?comment: (Elements::Comment | Hash[Symbol, untyped] | String)?, ?raw_value: String?, ?number_format: String?, ?date1904: bool?, ?threaded_comments: Array[Elements::ThreadedComment | Hash[Symbol, untyped]]?) -> void
      def initialize(row_index:, column_index:, value: nil, formula: nil, style_index: nil, unmapped_data: nil, errors: nil, hyperlink: nil, comment: nil, raw_value: nil, number_format: nil, date1904: nil, threaded_comments: nil)
        @row_index = row_index
        @column_index = column_index
        value = value.name if value.is_a?(Symbol)
        # A formula given as the value, as a row of a builder takes it, is the formula of the cell.
        if value.is_a?(Formula)
          formula ||= value
          value = value.cached_value
        end
        formula = self.class.normalize_formula(formula)
        if (serial = self.class._serial(value, date1904))
          @given_date = Elements.frozen_value(value)
          date1904 = date1904 ? true : false
          # "General" is no format for a date, as in a built workbook.
          @default_format = number_format.nil? || number_format == "General"
          @plain_format = number_format if @default_format
          number_format = self.class._date_format(value) if @default_format
          formula = formula.with(cached_value: serial) if formula&.cached_value.equal?(value)
          value = serial
        end
        @value = value
        @formula = formula
        @style_index = Elements.style_index!(self.class, style_index)
        @unmapped_data = Elements.frozen_value(unmapped_data || EMPTY_HASH)
        @errors = (errors ? ValidationError.list(errors) : self.class.validate(row_index, column_index, value)).freeze
        @hyperlink = case hyperlink
                     when Hash
                       Hyperlink.new(**hyperlink)
                     when String
                       (Hyperlink.new(url: hyperlink) unless hyperlink.empty?)
                     else
                       hyperlink
                     end
        @comment = case comment
                   when nil, Comment
                     comment
                   when String
                     (Comment.new(text: comment) unless comment.empty?)
                   when Hash
                     Comment.new(**comment)
                   else
                     Comment.new(text: comment.to_s)
                   end
        @raw_value = Elements.frozen_value(raw_value)
        @format_code = Elements.frozen_value(number_format)
        # nil is kept: a cell that does not say its date system has the one of its workbook.
        @date1904 = date1904.nil? ? nil : date1904 && true
        @threaded_comments = if threaded_comments
                               threaded_comments.map do |tc|
                                 case tc
                                 when ThreadedComment then tc
                                 else ThreadedComment.new(**tc)
                                 end
                               end.freeze
                             else
                               EMPTY_ARRAY
                             end
        freeze
      end

      # @api private
      # rubocop:disable Style/OptionalBooleanParameter
      def self.fast_create(row_index, column_index, value, style_index = nil, formula = nil, raw_value = nil, format_code = nil, date1904 = false)
        allocate.__send__(:init_fast, row_index, column_index, value, style_index, formula, raw_value, format_code, date1904)
      end
      # rubocop:enable Style/OptionalBooleanParameter

      # Assigns instance variables directly, in the same order as #initialize, for
      # fast_create. One method call instead of one instance_variable_set per variable.
      # Unlike #initialize, it takes the formula only as an Elements::Formula.
      # @api private
      #: (untyped row_index, untyped column_index, untyped value, untyped style_index, Elements::Formula? formula, String? raw_value, String? format_code, bool date1904) -> Cell
      def init_fast(row_index, column_index, value, style_index, formula, raw_value, format_code, date1904)
        @row_index = row_index
        @column_index = column_index
        @value = value
        @formula = formula
        @style_index = style_index
        @unmapped_data = EMPTY_HASH
        @errors = EMPTY_ERRORS
        @hyperlink = nil
        @comment = nil
        @raw_value = raw_value
        @format_code = format_code
        @date1904 = date1904 ? true : false
        @threaded_comments = EMPTY_ARRAY
        freeze
      end
      private :init_fast

      # Returns whether a file has the cell without a style in a row or a column that has one, where it has the
      # first style of the workbook.
      #
      # @api private
      #: () -> bool
      def _unstyled_in_file? = @unstyled_in_file ? true : false

      # Returns the cell as one that a file has without a style in a row or a column that has one.
      #
      # @api private
      #: () -> Elements::Cell
      def _as_unstyled_in_file
        cell = dup
        cell.instance_variable_set(:@unstyled_in_file, true)
        cell.freeze
      end

      # Returns the value, or the cached result when the value is a formula.
      #: () -> untyped
      def computed_value
        case formula = value
        when Formula then formula.cached_value
        else formula
        end
      end
      private :computed_value

      # Returns the serial number of a Date or a Time, or nil for another value and for a date that the date
      # system does not have, which {Workbook#errors} reports.
      #
      # @api private
      #: (untyped value, untyped date1904) -> Numeric?
      def self._serial(value, date1904)
        case value
        when nil, String, Numeric then nil
        when Time, DateTime then Ooxml::Utils.datetime_to_serial(value, date1904: date1904 ? true : false)
        when Date then Ooxml::Utils.date_to_serial(value, date1904: date1904 ? true : false)
        else Ooxml::Utils.datetime_to_serial(Ooxml::WorksheetWriter::TimeLike.to_time(value), date1904: date1904 ? true : false) if value.is_a?(Time)
        end
      rescue ArgumentError
        nil
      end

      # Returns the number format of a Date or a Time that is given without one.
      #
      # @api private
      #: (untyped value) -> String
      def self._date_format(value)
        value.is_a?(Date) && !value.is_a?(DateTime) ? DslHelpers::DATE_NUMBER_FORMAT : DslHelpers::TIME_NUMBER_FORMAT
      end

      # The Date or the Time that this cell was given and holds as a serial number, or nil. A workbook with the
      # other date system writes another number for it.
      #
      # @api private
      #: () -> untyped
      def _given_date
        @given_date
      end

      # @api private
      #: (untyped formula) -> Elements::Formula?
      def self.normalize_formula(formula)
        case formula
        when Formula
          formula
        when Hash
          expr = (formula[:expression] || formula[:formula]).to_s.delete_prefix("=")
          return nil if expr.empty? && !(formula[:shared] || formula[:shared_index])

          Formula.new(
            expression: expr,
            cached_value: formula[:cached_value] || formula[:value],
            type: formula[:type],
            ref: formula[:ref],
            shared_index: formula[:shared_index]&.to_i,
            calculate_always: formula[:calculate_always],
            always_calculate_array: formula[:always_calculate_array],
            assign_to_name: formula[:assign_to_name],
            data_table_2d: formula[:data_table_2d],
            data_table_row: formula[:data_table_row],
            data_table_ref1: formula[:data_table_ref1],
            data_table_ref2: formula[:data_table_ref2]
          )
        else
          # A String, or nil, which has no text.
          expr = formula.to_s.delete_prefix("=")
          Formula.new(expression: expr) unless expr.empty?
        end
      end

      # Returns whether another cell has identical attributes.
      #
      # @param other [Object]
      # @return [Boolean]
      #: (untyped other) -> bool
      def ==(other)
        other.is_a?(Cell) &&
          row_index == other.row_index &&
          column_index == other.column_index &&
          value == other.value &&
          formula == other.formula &&
          style_index == other.style_index &&
          unmapped_data == other.unmapped_data &&
          errors == other.errors &&
          hyperlink == other.hyperlink &&
          comment == other.comment &&
          @format_code == other.number_format &&
          threaded_comments == other.threaded_comments
      end

      # Compares as Hash keys are compared: 1 and 1.0 are equal values, and different keys.
      #
      # @param other [Object]
      # @return [Boolean]
      #: (untyped other) -> bool
      def eql?(other)
        other.is_a?(Cell) && compared_attributes.eql?(other.compared_attributes)
      end

      # Computes hash code based on all cell attributes.
      #
      # @return [Integer]
      #: () -> Integer
      def hash
        compared_attributes.hash
      end

      # The attributes that make two cells the same key. The raw value is how a file spells the value, as
      # 1E-3 for 0.001, and makes no other cell.
      #
      # @api private
      #: () -> Array[untyped]
      def compared_attributes
        [row_index, column_index, value, formula, style_index, unmapped_data, errors, hyperlink, comment, @format_code, threaded_comments]
      end
      protected :compared_attributes

      # Deconstructs cell attributes for pattern matching.
      #
      # @param _keys [Array<Symbol>, nil]
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? _keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(_keys)
        {
          ref: ref,
          row_index: @row_index,
          column_index: @column_index,
          value: @value,
          formula: @formula,
          style_index: @style_index,
          number_format: @format_code,
          hyperlink: @hyperlink,
          comment: @comment,
          threaded_comments: @threaded_comments
        }.freeze
      end

      # Returns a Hash mapping cell attributes to their values (excluding internal `:errors` and `:unmapped_data`).
      # 0.6.0 leaves out the hyperlink, the comment, the threaded comments, and the number format, which the worksheet
      # and the style hold.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        {
          row_index: @row_index,
          column_index: @column_index,
          value: @value,
          formula: @formula,
          style_index: @style_index,
          hyperlink: @hyperlink && Elements.handed_out(@hyperlink),
          comment: @comment && Elements.handed_out(@comment),
          raw_value: @raw_value,
          number_format: @format_code && Elements.handed_out(@format_code),
          date1904: @date1904,
          threaded_comments: @threaded_comments&.any? ? Elements.handed_out(@threaded_comments) : @threaded_comments
        }.freeze
      end

      # The keywords that {#with} accepts.
      WITH_KEYWORDS = %i[
        row_index column_index value formula style style_index unmapped_data errors hyperlink comment raw_value
        number_format date1904 threaded_comments
      ].freeze #: Array[Symbol]
      private_constant :WITH_KEYWORDS

      # Returns a new Cell with specified attribute overrides.
      # A new row index, column index, or value is validated again unless +errors:+ is given.
      # A new value of a cell with a formula is the result that the formula has until the next calculation;
      # give +formula: nil+ with it to replace the formula.
      # A new +style_index:+ leaves {#number_format} as it was read, by which {#typed_value} and
      # {#formatted_value} convert the value; give +number_format:+ beside it to change both. What is written
      # is the format of the style.
      # The hyperlink, the comment, and the threaded comments of a cell are held by its worksheet, which is
      # what is written: give new ones to {Elements::Worksheet#with}. One given here raises
      # ArgumentError.
      #
      # @example Replace a formula by a value
      #   cell.with(value: 10, formula: nil)
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Elements::Cell]
      # @raise [ArgumentError] If a key is not an attribute of the cell.
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> Elements::Cell
      def with(**changes)
        raise ArgumentError, "unknown keyword: :format_code for Xlsxrb::Elements::Cell#with; use :number_format" if changes.key?(:format_code)
        raise ArgumentError, "unknown keyword: :style for #{self.class}; #{REMOVED_KEYWORDS[:style]}" if changes.key?(:style)

        changes.each_key { |key| raise ArgumentError, "unknown keyword: #{key.inspect}" unless WITH_KEYWORDS.include?(key) }

        outside = !Deprecation.called_from_library?
        check_sheet_attributes(changes) if outside
        # Its other attributes are not checked, for speed.
        given = changes.slice(:raw_value, :formula, :unmapped_data, :errors).reject { |name, value| value == public_send(name) } if outside

        revalidate = changes.key?(:row_index) || changes.key?(:column_index) || changes.key?(:value)
        if changes.key?(:value)
          new_value = changes[:value]
          if new_value.is_a?(Formula)
            changes[:formula] ||= new_value
            new_value = changes[:value] = new_value.cached_value
          end
          changes[:formula] = @formula.with(cached_value: new_value) if !changes.key?(:formula) && @formula.is_a?(Formula) && !@formula.cached_value.nil?
          changes[:raw_value] = nil unless changes.key?(:raw_value) || new_value.eql?(value)
        end
        # A date that is still the one given is counted again, in the value and in the result of the formula.
        dated = @given_date && !changes.key?(:value)
        held_formula = @formula
        held_formula = held_formula.with(cached_value: @given_date) if dated && held_formula&.cached_value.eql?(value)
        # The format that a cell has from its style, or from a date that it was given, goes with either.
        kept_format = held_format unless changes.key?(:style_index) && changes[:style_index].nil?
        cell = self.class.new(
          row_index: changes.fetch(:row_index, row_index),
          column_index: changes.fetch(:column_index, column_index),
          value: changes.fetch(:value, dated ? @given_date : value),
          formula: changes.fetch(:formula, held_formula),
          style_index: changes.fetch(:style_index, style_index),
          unmapped_data: changes.fetch(:unmapped_data, unmapped_data),
          errors: changes.fetch(:errors, (errors unless revalidate)),
          hyperlink: changes.fetch(:hyperlink, hyperlink),
          comment: changes.fetch(:comment, comment),
          raw_value: changes.fetch(:raw_value, raw_value),
          number_format: changes.fetch(:number_format, kept_format),
          date1904: changes.fetch(:date1904, @date1904),
          threaded_comments: changes.fetch(:threaded_comments, threaded_comments)
        )
        DslHelpers.later_problems(cell, given).each { |problem| Deprecation.warn(problem, uplevel: nil) } if given
        @unstyled_in_file && !changes.key?(:style_index) ? cell._as_unstyled_in_file : cell
      end

      # Returns the number format without the one that a date is given.
      #: () -> String?
      def held_format
        @default_format ? @plain_format : @format_code
      end
      private :held_format

      # Returns whether the value is a day, with or without a time, that counts from another first day than those
      # of a workbook of the date system +other+. A cell that does not say its date system has that of its workbook.
      #
      # @api private
      #: (bool other) -> bool
      def _foreign_date?(other)
        return false if @date1904.nil? || @date1904 == other
        return true if @given_date

        @value.is_a?(Numeric) && @value >= 1 && %i[date datetime].include?(NumberFormatter.format_type(@format_code))
      end

      # Returns the cell with the same day in the date system of +date1904+, or with the Date or the Time if that
      # does not have it, which {Workbook#errors} reports.
      #
      # @api private
      #: (bool date1904) -> Elements::Cell
      def _in_date_system(date1904)
        return with(date1904: date1904) if @given_date

        serial = value + (date1904 ? -DATE_SYSTEM_DAYS : DATE_SYSTEM_DAYS)
        with(value: serial.negative? ? typed_value : serial, date1904: date1904)
      end

      # The days between the first days of the two date systems.
      DATE_SYSTEM_DAYS = 1462
      private_constant :DATE_SYSTEM_DAYS

      # The attributes of a cell that its worksheet holds, by the attribute of the worksheet.
      SHEET_ATTRIBUTES = { hyperlink: :hyperlinks, comment: :comments, threaded_comments: :threaded_comments }.freeze
      private_constant :SHEET_ATTRIBUTES

      # Returns the messages about what +cell+ was given and is not written, as {#with} rejects it. What {#to_h} of a cell
      # returned is not reported, since 0.6.0 leaves it out there.
      #
      # @param cell [Elements::Cell]
      # @param given [Hash{Symbol => Object}] The keywords that it was made with.
      # @return [Array<String>]
      # @api private
      #: (Elements::Cell cell, Hash[Symbol, untyped] given) -> Array[String]
      def self._unwritten(cell, given)
        return EMPTY_ARRAY unless given[:hyperlink] || given[:comment] || given[:threaded_comments] || given[:number_format]

        given = given.reject { |_name, value| Elements.handed_out?(value) }
        problems = SHEET_ATTRIBUTES.filter_map do |name, held|
          next if given[name].nil? || [nil, EMPTY_ARRAY].include?(cell.public_send(name))

          "The #{name} given to Elements::Cell.new is not written; give it to the worksheet with Elements::Worksheet#with(#{held}:)"
        end
        # The format of a date is written without a style too, and a cell without a style is General.
        return problems if [nil, "General"].include?(given[:number_format]) || given[:style_index] || cell.date_format?

        problems << "The number_format given to Elements::Cell.new is not written; give style_index: the index of a style of the workbook that has the number format"
      end

      # Rejects a new value of an attribute that the worksheet holds.
      #: (Hash[Symbol, untyped] changes) -> void
      def check_sheet_attributes(changes)
        SHEET_ATTRIBUTES.each do |name, held|
          next if !changes.key?(name) || changes[name] == public_send(name)

          raise ArgumentError, "The #{name} given to Elements::Cell#with is not written; give it to the worksheet with Elements::Worksheet#with(#{held}:)"
        end
        return if !changes.key?(:number_format) || changes.key?(:style_index) || [number_format, held_format].include?(changes[:number_format]) || (@default_format && changes[:number_format].nil?)

        raise ArgumentError, "The number_format given to Elements::Cell#with is not written; give style_index: the index of a style of the workbook that has the number format"
      end
      private :check_sheet_attributes

      # Returns whether the cell is valid according to OOXML specifications.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns a one-line summary with the position and value, followed by the formula, style,
      # number format, and errors that the cell has.
      #
      # @return [String]
      #: () -> String
      def inspect
        shown = { row_index: row_index, column_index: column_index, value: value }
        shown[:formula] = formula.expression if formula
        shown[:style_index] = style_index if style_index
        shown[:number_format] = number_format if number_format
        shown[:errors] = errors.map(&:to_s) unless errors.empty?
        "#<#{self.class} #{shown.map { |name, attribute| "#{name}=#{attribute.inspect}" }.join(", ")}>"
      end

      # Returns the Excel-style reference (e.g. "A1", "B2").
      #
      # @return [String]
      # @api public
      #: () -> String
      def ref
        "#{self.class._column_letter(column_index)}#{row_index + 1}".freeze
      end

      # Returns whether the cell contains a formula.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def formula?
        !formula_expression.nil?
      end

      # Returns the formula expression string without leading '=', or nil.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def formula_expression
        # A shared formula has its text in the first of its cells.
        text = formula&.expression.to_s
        text unless text.empty?
      end

      # Returns whether the cell contains a hyperlink. One on a range is not of the cell; see {#url}.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hyperlink?
        case hyperlink
        when nil then false
        when Elements::Hyperlink then !hyperlink.empty?
        else true
        end
      end

      # Returns the hyperlink target URL or location string, or nil. A link on a range such as "A1:B2" is a
      # part of the sheet and not of its cells: {Worksheet#hyperlink} finds it for each cell of the range.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def url
        case hyperlink
        when Elements::Hyperlink
          (hyperlink.url || hyperlink.location)&.to_s
        end
      end

      # Returns the hyperlink tooltip (ScreenTip) text, or nil.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def tooltip
        case hyperlink
        when Elements::Hyperlink
          hyperlink.tooltip&.to_s
        end
      end

      # Returns whether the cell contains a comment or note.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def comment?
        comment ? !comment.empty? : false
      end

      # Returns the plain text of the cell comment or note, or nil.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def comment_text
        comment&.text&.to_s
      end

      # Returns whether the cell contains any threaded comments.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def threaded_comment?
        !@threaded_comments.empty?
      end

      # Returns the root threaded comment for this cell, or nil.
      #
      # @return [Elements::ThreadedComment, nil]
      # @api public
      #: () -> Elements::ThreadedComment?
      def threaded_comment
        @threaded_comments.first
      end

      # Returns the formatted string representation of the cell value according to its format code.
      #
      # @param custom_format_code [String, Integer, nil] Optional format code, or number of a built-in format, in place of the cell's.
      # @return [String, nil]
      # @api public
      #: (?(String | Integer)? custom_format_code) -> String?
      def formatted_value(custom_format_code = nil)
        return nil if value.nil?

        formatted = NumberFormatter.formatted(value, custom_format_code || @format_code, date1904: date1904?)
        # A String the caller gave as the value stays the caller's; a String made here is frozen.
        formatted.equal?(value) ? formatted : formatted.freeze
      end

      # Returns the classified format category for this cell (:date, :datetime, :time, :number, :text, :general, or nil).
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def format_type
        NumberFormatter.format_type(@format_code)
      end

      # Returns the number format code for this cell.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def number_format
        @format_code
      end

      # Returns whether the cell has a date, datetime, or time format.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date_format?
        NumberFormatter.date_format?(@format_code)
      end

      # Returns whether the cell has a datetime format (date with time).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def datetime_format?
        @format_code ? NumberFormatter.datetime_format?(@format_code) : false
      end

      # Returns whether the cell has a date-only format.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date_only_format?
        NumberFormatter.date_only_format?(@format_code)
      end

      # Returns whether the cell has a time-only format.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def time_format?
        NumberFormatter.time_format?(@format_code)
      end

      # Returns whether the cell belongs to a workbook using the 1904 date system.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date1904?
        @date1904 ? true : false
      end

      # Returns the cell value coerced to Date or Time when a numeric value carries
      # a date, datetime, or time number format; otherwise returns {#value}.
      #
      # @example
      #   cell = Elements::Cell.new(row_index: 0, column_index: 0, value: 46_023, number_format: "yyyy-mm-dd")
      #   cell.typed_value #=> #<Date: 2026-01-01>
      #
      # @return [Object, nil]
      # @api public
      #: () -> untyped
      def typed_value
        self.class.coerce_typed_value(@value, @format_code, date1904: date1904?)
      end

      # Coerces a numeric cell value to Date or Time when +format_code+ denotes a date/datetime/time format.
      #
      # @api private
      #: (untyped value, String? format_code, date1904: bool) -> untyped
      def self.coerce_typed_value(value, format_code, date1904:)
        return value unless value.is_a?(Numeric)

        case NumberFormatter.format_type(format_code)
        when :date
          Ooxml::Utils.serial_to_date(value, date1904: date1904)
        when :datetime, :time
          Ooxml::Utils.serial_to_datetime(value, date1904: date1904)
        else
          value
        end
      rescue ArgumentError
        # A serial number outside the dates Excel supports.
        value
      end

      # Returns the string representation of the cell value.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        value.to_s
      end

      # Converts the cell value to Integer.
      # For {Elements::Formula}, converts its cached value. For {Elements::RichText}, converts its plain text.
      # Non-numeric types such as +nil+, booleans, and {Elements::CellError} return +0+.
      # Non-finite floats (+Float::NAN+, +Float::INFINITY+) raise +FloatDomainError+, matching Ruby's +Float#to_i+.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def to_i
        val = computed_value
        case val
        when Numeric, String then val.to_i
        when RichText then to_s.to_i
        else 0
        end
      end

      # Converts the cell value to Float.
      # For {Elements::Formula}, converts its cached value. For {Elements::RichText}, converts its plain text.
      # Non-numeric types such as +nil+, booleans, and {Elements::CellError} return +0.0+.
      #
      # @return [Float]
      # @api public
      #: () -> Float
      def to_f
        val = computed_value
        case val
        when Numeric, String then val.to_f
        when RichText then to_s.to_f
        else 0.0
        end
      end

      # Converts the cell value (numeric serial date, or date string/RichText) to Date.
      # For {Elements::Formula}, converts its cached value. Out-of-range serials and unparseable values return +nil+.
      # Text without a year, a month, and a day, such as "12" or "10:30", is no date and returns +nil+;
      # +Date.parse(cell.to_s)+ fills in what it leaves out from today.
      #
      # @return [Date, nil]
      # @api public
      #: () -> Date?
      def to_date
        val = computed_value
        case val
        when Date then val
        when Time then val.to_date.freeze
        when Numeric
          begin
            Ooxml::Utils.serial_to_date(val, date1904: date1904?)
          rescue StandardError
            nil
          end
        when String, RichText
          text_date(val.to_s)
        end
      end

      # Converts the cell value (numeric serial datetime, or datetime string/RichText) to Time.
      # The serial number of a day is converted to UTC midnight, and a file has no time zone: a cell that was given
      # a Time of another zone returns a UTC time with the same hour.
      # For {Elements::Formula}, converts its cached value. Out-of-range serials and unparseable values return +nil+.
      # Text without a year, a month, and a day returns +nil+, as in {#to_date}. Text without a time zone is
      # read as UTC, as numbers and dates are; +Time.parse(cell.to_s)+ reads it in the local time zone.
      #
      # @return [Time, nil]
      # @api public
      #: () -> Time?
      def to_time
        val = computed_value
        case val
        when Time then val
        when Date
          (val.instance_of?(Date) ? Time.utc(val.year, val.month, val.day) : val.to_time).freeze
        when Numeric
          begin
            Ooxml::Utils.serial_to_datetime(val, date1904: date1904?)
          rescue StandardError
            nil
          end
        when String, RichText
          text_time(val.to_s)
        end
      end

      # Returns the day that +text+ names, or nil if it names none.
      #: (String text) -> Date?
      def text_date(text)
        Date.parse(text).freeze if full_date?(Date._parse(text))
      rescue StandardError
        nil
      end
      private :text_date

      # Returns the time that +text+ names, in UTC unless it has a time zone, or nil if it names no day.
      #: (String text) -> Time?
      def text_time(text)
        return unless text_date(text)

        moment = DateTime.parse(text)
        fields = [moment.year, moment.month, moment.day, moment.hour, moment.minute, moment.sec + moment.sec_fraction] #: Array[untyped]
        offset = (moment.offset * 86_400).to_i
        (offset.zero? ? Time.utc(*fields) : Time.new(*fields, offset)).freeze
      end
      private :text_time

      # Whether the parts that Date._parse finds name a day: a year with a month and a day, with a day
      # of the year, or with a week and a weekday.
      #: (Hash[Symbol, untyped] parts) -> bool
      def full_date?(parts)
        [%i[year mon mday], %i[year yday], %i[cwyear cweek cwday]].any? { |names| names.all? { |name| parts.key?(name) } }
      end
      private :full_date?

      # Pure calculation: converts a 0-based column index to an Excel letter.
      #
      # @param index [Integer] 0-based column index.
      # @return [String] Excel column letter.
      # @api private
      #: (Integer index) -> String
      def self.calculate_column_letter(index)
        result = +""
        i = index
        loop do
          result.prepend(("A".ord + (i % 26)).chr)
          i = (i / 26) - 1
          break if i.negative?
        end
        result
      end

      # Cache column letters up to Excel's limit (16,384)
      @column_letters = (0...16_384).map { |index| calculate_column_letter(index).freeze }.freeze

      # @api private
      def self._column_letter(index)
        raise ArgumentError, "Column index must be a non-negative Integer, got #{index.inspect}" unless index.is_a?(Integer) && index >= 0

        @column_letters[index] || calculate_column_letter(index)
      end

      # Pure calculation: converts an uppercase column letter string to a 0-based index.
      #
      # @param letter [String] Uppercase column letter string (e.g. "A", "AA").
      # @return [Integer] 0-based column index.
      # @api private
      #: (String letter) -> Integer
      def self.calculate_column_index(letter)
        letter.bytes.reduce(0) { |acc, b| (acc * 26) + (b - 64) } - 1
      end

      # @api private
      def self._column_index(letter)
        case letter
        when Integer
          index = letter
        when String, Symbol
          text = letter.to_s
          return calculate_column_index(text.upcase) if text.match?(/\A[a-zA-Z]{1,32}\z/)
          raise ArgumentError, "Invalid column letter: #{letter.inspect}; pass an Integer for a column index" if text.match?(/\A-?\d+\z/)
        end
        raise ArgumentError, "Invalid column letter: #{letter.inspect}" unless index
        raise ArgumentError, "Column index must be >= 0, got #{index}" if index.negative?

        index
      end

      # Returns the cells of the columns that +range+ covers (Integer, String letter, or Symbol endpoints),
      # one entry for each column in column order, with nil for a column that has no cell.
      # A range without an end stops at the last column that has a cell. A negative end of the range counts
      # from one past that column; what lies before the first column is left out.
      #
      # @api private
      #: (Array[Elements::Cell] cells, (Range[Integer?] | Range[String?] | Range[Symbol?]) range) -> Array[Elements::Cell?]
      def self._slice_row_cells(cells, range)
        size = cells.map { |cell| cell.column_index + 1 }.max.to_i
        first = _slice_endpoint(range.begin, size).to_i
        last = _slice_endpoint(range.end, size)
        last = if last.nil? then size - 1
               elsif range.exclude_end? then last - 1
               else last
               end
        # The first cell of a column is the one that cell_at returns.
        by_column = cells.reverse_each.to_h { |cell| [cell.column_index, cell] }
        ([first, 0].max..last).map { |column| by_column[column] }.freeze
      end

      # Returns the cell of +cells+ at the negative column +index+, which counts from one past the last
      # column that has a cell, as a negative index of Array#[] counts from the size of the Array.
      # nil when the index lies before the first column or the column has no cell.
      #
      # @api private
      #: (Array[Elements::Cell] cells, Integer index) -> Elements::Cell?
      def self._cell_from_end(cells, index)
        column = index + cells.map(&:column_index).max.to_i + 1
        cells.find { |cell| cell.column_index == column } unless column.negative?
      end

      #: ((Integer | String | Symbol)? endpoint, Integer size) -> Integer?
      def self._slice_endpoint(endpoint, size)
        case endpoint
        when nil then nil
        when Integer then endpoint.negative? ? endpoint + size : endpoint
        else _column_index(endpoint)
        end
      end
      private_class_method :_slice_endpoint

      # The length up to which a text is read as a cell reference. "XFD1048576" is the last one of a sheet.
      MAX_REF_LENGTH = 32
      private_constant :MAX_REF_LENGTH

      # @api private
      def self._parse_ref(ref)
        return nil unless ref

        bytes = ref.b
        len = bytes.bytesize
        # Reading the number of a text of any length takes time proportional to the square of its length.
        return nil if len > MAX_REF_LENGTH

        col = 0
        i = 0
        while i < len
          b = bytes.getbyte(i)
          if b.between?(65, 90)
            col = (col * 26) + (b - 64)
            i += 1
          elsif b.between?(97, 122)
            col = (col * 26) + (b - 96)
            i += 1
          else
            break
          end
        end
        return nil if i.zero?

        # Without a row, the rest is empty and does not match.
        row_part = bytes.byteslice(i, len)
        return nil unless row_part.match?(/\A[1-9]\d*\z/)

        [Integer(row_part) - 1, col - 1]
      end

      # Returns whether the coordinates are within OOXML limits (row: 0..1,048,575, col: 0..16,383).
      #
      # @param row_index [Integer] 0-based row index.
      # @param column_index [Integer] 0-based column index.
      # @return [Boolean]
      #: (untyped row_index, untyped column_index) -> bool
      def self.valid_coordinates?(row_index, column_index)
        row_index.instance_of?(Integer) && row_index >= 0 && row_index < 1_048_576 &&
          column_index.instance_of?(Integer) && column_index >= 0 && column_index < 16_384
      end

      # Returns the text that a file stores for +value+, which a loaded cell has as its raw value:
      # "1" or "0" for a boolean, and a BigDecimal without an exponent.
      #
      # @api private
      #: (untyped value) -> String?
      def self._raw_value_for(value)
        case value
        when true then "1"
        when false then "0"
        when BigDecimal then value.to_s("F").freeze
        when String, nil then value
        else value.to_s.freeze
        end
      end

      # Returns whether the value is a number that a cell can hold: an Integer, or a Float or
      # BigDecimal other than NaN and the infinities. A Rational or Complex is not, because
      # neither has a decimal form that reads back as the same number.
      #
      # @param value [Object]
      # @return [Boolean]
      #: (untyped value) -> bool
      def self.valid_number?(value)
        case value
        when Integer then true
        when Float, BigDecimal then value.finite?
        else false
        end
      end

      # Returns whether the value type is supported by OOXML specifications.
      #
      # @param value [Object]
      # @return [Boolean]
      #: (untyped value) -> bool
      def self.valid_value?(value)
        case value
        when nil, String, true, false, Date, Formula, RichText, CellError
          true
        when Numeric
          valid_number?(value)
        else
          value.is_a?(Time)
        end
      end

      # Validates cell coordinates and value type against OOXML specifications.
      #
      # @param row_index [Integer]
      # @param column_index [Integer]
      # @param value [Object]
      # @return [Array<Elements::ValidationError>] List of errors.
      # @api private
      #: (untyped row_index, untyped column_index, untyped value) -> Array[Elements::ValidationError]
      def self.validate(row_index, column_index, value)
        valid_val = valid_value?(value)
        # Text is no longer in UTF-16 code units than in bytes, so only text over the limit in bytes is measured.
        utf16_len = Ooxml::Utils.utf16_length(value) if value.is_a?(String) && value.bytesize > 32_767
        too_long = !utf16_len.nil? && utf16_len > 32_767
        too_large = value.is_a?(Numeric) && valid_val && !value.to_f.finite?
        unreadable = value.is_a?(String) && !Ooxml::Utils.utf8_text(value).valid_encoding?
        return EMPTY_ERRORS if valid_coordinates?(row_index, column_index) && valid_val && !too_long && !too_large && !unreadable

        errs = []
        errs << ValidationError.new(message: "row_index must be a non-negative Integer (got #{row_index.inspect})") if !row_index.instance_of?(Integer) || row_index.negative?
        errs << ValidationError.new(message: "column_index must be a non-negative Integer (got #{column_index.inspect})") if !column_index.instance_of?(Integer) || column_index.negative?
        errs << ValidationError.new(message: "row_index must be < 1048576 (got #{row_index}, max row is 1048575)") if row_index.instance_of?(Integer) && row_index >= 1_048_576
        errs << ValidationError.new(message: "column_index must be < 16384 (got #{column_index}, max column is XFD=16383)") if column_index.instance_of?(Integer) && column_index >= 16_384
        errs << ValidationError.new(message: "unsupported value type: #{value.class} (#{value.inspect}) — supported types: String, Integer, finite Float or BigDecimal, true/false, Date, Time, Formula, RichText, CellError, or nil") unless valid_val
        errs << ValidationError.new(message: "cell text exceeds Excel limit of 32,767 characters (counted in UTF-16 code units, got #{utf16_len})") if too_long
        errs << ValidationError.new(message: "cell text has bytes that are no characters in UTF-8 (got #{value[0, 60].inspect})") if unreadable
        errs << ValidationError.new(message: "cell number is larger than #{Float::MAX}, and Excel does not open a file with it") if too_large
        errs
      end
    end
  end
end
