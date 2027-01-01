# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Represents a single row in a worksheet.
    # All row and column indices are 0-based.
    #
    # @example Access cell by index or symbol
    #   row = sheet.row_at(0)
    #   cell = row[0]       # cell at column 0
    #   row.values          # array of cell values
    #   row.to_a            # array of Cell objects
    #
    # @api public
    class Row
      include ValueObject

      [Enumerable].each { |m| include m }

      value_attributes :index, :cells, :height, :hidden, :custom_height, :collapsed, :outline_level, :style_index, :unmapped_data, :errors

      # The types that builders check for the options of a row; see {AttributeTypes}.
      ATTRIBUTE_TYPES = {
        height: :number, hidden: :boolean, custom_height: :boolean, collapsed: :boolean, outline_level: AttributeTypes::OUTLINE_LEVEL
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      # 0-based row index.
      attr_reader :index #: Integer
      # Cells in this row.
      attr_reader :cells #: Array[Elements::Cell]
      # Row height in points, or nil.
      attr_reader :height #: (Float | Integer)?
      # Grouping/outline level, or nil.
      attr_reader :outline_level #: Integer?
      # Default row style identifier or index, or nil.
      attr_reader :style_index #: Integer?
      # Preserved OpenXML attributes or elements not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Validation errors recorded for this row.
      attr_reader :errors #: Array[Elements::ValidationError]

      # @param index [Integer] 0-based row index. It is not checked here, for speed: nil raises ArgumentError when the
      #   workbook is written, and {Workbook#errors} reports it.
      # @param cells [Array<Elements::Cell>] Cells in this row.
      # @param height [Float, Integer, nil] Row height in points.
      # @param hidden [Boolean] Whether the row is hidden.
      # @param custom_height [Boolean, nil] Whether the height was set, and not fitted to the cells by the spreadsheet. If nil, it was where
      #   there is a height.
      # @param collapsed [Boolean] Whether the row is collapsed.
      # @param outline_level [Integer, nil] Grouping/outline level.
      # @param style_index [Integer, nil] Default row style index.
      # @param unmapped_data [Hash] Additional metadata.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      #: (index: Integer, ?cells: Array[Elements::Cell], ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool?, ?collapsed: bool, ?outline_level: Integer | nil, ?style_index: (Integer | Symbol | String | Hash[Symbol, untyped] | nil), ?unmapped_data: Hash[untyped, untyped], ?errors: Array[Elements::ValidationError | String]?) -> void
      def initialize(index:, cells: EMPTY_CELLS, height: nil, hidden: false, custom_height: nil, collapsed: false,
                     outline_level: nil, style_index: nil, unmapped_data: EMPTY_HASH, errors: nil)
        @index = index
        @cells = cells.freeze
        @height = height
        @hidden = hidden ? true : false
        @custom_height = if custom_height.nil?
                           !height.nil?
                         else
                           (custom_height ? true : false)
                         end
        @collapsed = collapsed ? true : false
        @outline_level = outline_level
        @style_index = Elements.style_index!(self.class, style_index)
        @unmapped_data = Elements.frozen_value(unmapped_data)
        @errors = (errors ? ValidationError.list(errors) : self.class.validate(index, cells)).freeze
        freeze
        # The caller is looked up only for what is wrong, for speed.
        return if cells.instance_of?(Array) && cells.all?(Cell) && unmapped_data.instance_of?(Hash) && (errors.nil? || errors.instance_of?(Array))

        DslHelpers.check_given_values(self, { cells: cells, unmapped_data: unmapped_data, errors: errors }) unless Deprecation.called_from_library?(through: "new")
      end

      # Returns a new Row with specified attributes replaced.
      # A new index or new cells are validated again unless +errors:+ is given. A new height counts as set.
      # The cells of the row move with it to a new index. What refers to them, such as a formula, a merged
      # range, or a comment, does not.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Elements::Row]
      # @api public
      #: (**untyped changes) -> Elements::Row
      def with(**changes)
        changes[:custom_height] = nil if changes.key?(:height) && !changes.key?(:custom_height)
        return super if !changes.key?(:index) && !changes.key?(:cells)

        index = changes[:index]
        changes[:cells] = cells.map { |cell| cell.is_a?(Cell) ? cell.with(row_index: index) : cell } if index && !changes.key?(:cells) && cells.is_a?(Array)
        super(errors: nil, **changes)
      end

      # Access a cell by 0-based column index, column letter/Symbol, or column range.
      #
      # @example
      #   row[0]          #=> Cell at column 0 (or nil if sparse)
      #   row["A"]        #=> Cell at column "A"
      #   row[:A]         #=> Cell at column "A"
      #   row[0..2]       #=> [Cell, nil, Cell] (one entry for each column; nil if sparse)
      #   row["A".."C"]   #=> [Cell, nil, Cell]
      #   row[:A..:C]     #=> [Cell, nil, Cell]
      #   row["B"..]      #=> [nil, Cell] (up to the last cell of the row)
      #   row[-1]         #=> The last cell of the row
      #   row[-2..]       #=> [nil, Cell] (the last two columns)
      #
      # @param col_index_or_range [Integer, String, Symbol, Range<Integer>, Range<String>, Range<Symbol>] Column index, column letter/Symbol, or column range.
      # @return [Elements::Cell, Array<Elements::Cell, nil>, nil] The cell of a column, or nil if the row has none there.
      #   For a range, a frozen Array with one entry for each column of the range, in column order, with nil for
      #   a column without a cell. A range without an end stops at the last column that has a cell.
      #   A negative column index counts from the end, as a negative index of Array#[] does: it is
      #   relative to one past the column index of the last cell of the row, so that +row[-1]+ is
      #   the last cell and +row[-2]+ is the cell of the column before it, or nil if the row has none
      #   there. An index that reaches before the first column returns nil.
      #   A negative end of a range counts from the end in the same way: +row[-2..]+ covers the last two
      #   columns. A range is always given as an Array: one that begins before the first column begins at it.
      # @api public
      #: (Integer | String | Symbol col_index_or_range) -> Elements::Cell?
      #: (Range[Integer?] | Range[String?] | Range[Symbol?] col_index_or_range) -> Array[Elements::Cell?]
      def [](col_index_or_range)
        case col_index_or_range
        when Range
          Cell._slice_row_cells(cells, col_index_or_range)
        when Integer
          col_index_or_range.negative? ? Cell._cell_from_end(cells, col_index_or_range) : cell_at(col_index_or_range)
        else
          cell_at(col_index_or_range)
        end
      end

      # Returns a new Row with an empty cell in each column that has none, up to the last cell or to
      # max_column, whichever is later.
      #
      # @param max_column [Integer, String, Symbol, nil] 0-based index or letter of the column to pad up to.
      # @return [Elements::Row]
      # @api public
      #: (?max_column: (Integer | String | Symbol)?) -> Elements::Row
      def padded(max_column: nil)
        return self if cells.empty?

        max_column = Cell._column_index(max_column) if max_column.is_a?(String) || max_column.is_a?(Symbol)
        max_c = [max_column || 0, *cells.map(&:column_index)].max.to_i
        return self if cells.size == max_c + 1

        is_d1904 = cells.first ? cells.first.date1904? : false
        cell_map = {}
        cells.each { |c| cell_map[c.column_index] = c }
        padded_cells = Array.new(max_c + 1)
        (0..max_c).each do |c_idx|
          padded_cells[c_idx] = cell_map[c_idx] || Cell.fast_create(index, c_idx, nil, nil, nil, nil, nil, is_d1904)
        end
        Row.new(
          index: index,
          cells: padded_cells,
          height: height,
          hidden: @hidden,
          custom_height: @custom_height,
          collapsed: @collapsed,
          outline_level: outline_level,
          style_index: style_index,
          unmapped_data: unmapped_data,
          errors: errors
        )
      end

      # Returns whether the row is hidden.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden
      end

      # Returns whether the row is collapsed.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def collapsed?
        @collapsed
      end

      # Returns whether custom height is set.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_height?
        @custom_height
      end

      # Deconstructs row values for positional pattern matching.
      #
      # @return [Array<Object>]
      # @api public
      #: () -> Array[untyped]
      def deconstruct
        values
      end

      # Deconstructs row attributes for pattern matching.
      #
      # @param _keys [Array<Symbol>, nil]
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? _keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(_keys)
        {
          index: index,
          cells: cells,
          values: values,
          height: height,
          hidden: hidden?,
          custom_height: custom_height?,
          collapsed: collapsed?,
          outline_level: outline_level,
          style_index: style_index
        }.freeze
      end

      # Returns a frozen Hash of row attributes.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def attributes
        h = {
          index: index,
          height: height,
          hidden: hidden?,
          custom_height: custom_height?,
          collapsed: collapsed?,
          outline_level: outline_level
        }
        h[:style_index] = style_index if style_index
        h.freeze
      end

      # Iterate over cells in this row.
      #
      # @example
      #   row.each do |cell|
      #     puts cell.value
      #   end
      #
      # @yield [cell]
      # @yieldparam cell [Elements::Cell]
      # @return [Enumerator, self]
      # @api public
      #: () { (Elements::Cell) -> void } -> self
      #: () -> Enumerator[Elements::Cell, self]
      def each(&)
        return to_enum(:each) unless block_given?

        cells.each(&)
        self
      end

      # Iterate over cells in this row.
      #
      # @example
      #   row.each_cell do |cell|
      #     puts "#{cell.ref}: #{cell.value}"
      #   end
      #
      # @yield [cell]
      # @yieldparam cell [Elements::Cell]
      # @return [Enumerator, self]
      # @api public
      #: () { (Elements::Cell) -> void } -> self
      #: () -> Enumerator[Elements::Cell, self]
      def each_cell(&)
        return to_enum(:each_cell) unless block_given?

        cells.each(&)
        self
      end

      # Returns whether the row is valid according to OOXML specifications.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns a one-line summary with the value of each cell, in the order of the cells,
      # instead of every attribute of every cell.
      #
      # @return [String]
      #: () -> String
      def inspect
        "#<#{self.class} index=#{index}, cell_values=#{map(&:value)}>"
      end

      # Returns whether the row contains no cell values (or all cell values are nil or empty strings).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        return true if cells.empty?

        cells.all? { |c| c.value.nil? || (c.value.is_a?(String) && c.value.empty?) }
      end

      # Returns the cell at the given 0-based column index, column letter, or Symbol, or nil.
      #
      # @param column_index [Integer, String, Symbol] 0-based column index or column letter/Symbol.
      # @return [Elements::Cell, nil]
      # @api public
      #: (Integer | String | Symbol column_index) -> Elements::Cell?
      def cell_at(column_index)
        col = column_index.is_a?(Integer) ? column_index : Cell._column_index(column_index)
        return nil unless col

        cells.find { |c| c.column_index == col }
      end

      # Returns cell values as an Array (sparse columns get nil).
      #
      # @param type_cast [Boolean] Whether to coerce date/time serial numbers into Date/Time instances.
      # @return [Array<Object>]
      # @api public
      #: (?type_cast: bool) -> Array[untyped]
      def values(type_cast: false)
        result = []
        each { |c| result[c.column_index] = type_cast ? c.typed_value : c.value }
        result.freeze
      end

      # Returns unparsed raw cell values as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def raw_values
        result = []
        each { |c| result[c.column_index] = c.raw_value }
        result.freeze
      end

      # Returns formatted string representations of cell values as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def formatted_values
        result = []
        each { |c| result[c.column_index] = c.formatted_value }
        result.freeze
      end

      # Returns formula expressions without leading '=' as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def formula_expressions
        result = []
        each { |c| result[c.column_index] = c.formula_expression }
        result.freeze
      end

      # Returns a Hash mapping row attributes to their values (excluding internal `:errors` and `:unmapped_data`).
      # Overrides `Enumerable#to_h` to match other Elements value objects.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        {
          index: @index,
          cells: @cells,
          height: @height,
          hidden: @hidden,
          custom_height: @custom_height,
          collapsed: @collapsed,
          outline_level: @outline_level,
          style_index: @style_index
        }.freeze
      end

      # Returns whether the row index is within valid OOXML range (0..1048575).
      #
      # @param index [Object]
      # @return [Boolean]
      #: (untyped index) -> bool
      def self.valid_index?(index)
        case index
        when Integer
          index >= 0 && index < 1_048_576
        else
          false
        end
      end

      # Validates row index and cells against OOXML limits.
      #
      # @param index [Integer]
      # @param cells [Array<Elements::Cell>]
      # @return [Array<Elements::ValidationError>] List of errors.
      # @api private
      #: (untyped index, untyped cells) -> Array[Elements::ValidationError]
      def self.validate(index, cells)
        errs = []
        case index
        when Integer
          if index.negative?
            errs << ValidationError.new(message: "index must be a non-negative Integer (got #{index})")
          elsif index >= 1_048_576
            errs << ValidationError.new(message: "index must be < 1048576 (got #{index}, max row is 1048575)")
          end
        else
          errs << ValidationError.new(message: "index must be a non-negative Integer (got #{index.inspect})")
        end
        errs << ValidationError.new(message: "cells must be an Array (got #{cells.class})") unless cells.is_a?(Array)
        errs.empty? ? EMPTY_ERRORS : errs
      end
    end
  end
end
