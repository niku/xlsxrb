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

      # 0-based row index.
      attr_reader :index #: Integer
      # Cells in this row.
      attr_reader :cells #: Array[Elements::Cell]
      # Row height in points, or nil.
      attr_reader :height #: (Float | Integer)?
      # Grouping/outline level, or nil.
      attr_reader :outline_level #: Integer?
      # Default row style identifier or index, or nil.
      attr_reader :style_index #: (Integer | Symbol | String | Hash[Symbol, untyped])?
      # Preserved OpenXML attributes or elements not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Validation errors recorded for this row.
      attr_reader :errors #: Array[Elements::ValidationError]

      # @param index [Integer] 0-based row index.
      # @param cells [Array<Elements::Cell>] Cells in this row.
      # @param height [Float, Integer, nil] Row height in points.
      # @param hidden [Boolean] Whether the row is hidden.
      # @param custom_height [Boolean] Whether custom height is set.
      # @param collapsed [Boolean] Whether the row is collapsed.
      # @param outline_level [Integer, nil] Grouping/outline level.
      # @param style_index [Integer, nil] Default row style index.
      # @param unmapped_data [Hash] Additional metadata.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      #: (index: Integer, ?cells: Array[Elements::Cell], ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool, ?collapsed: bool, ?outline_level: Integer | nil, ?style_index: (Integer | Symbol | String | Hash[Symbol, untyped] | nil), ?unmapped_data: Hash[untyped, untyped], ?errors: Array[Elements::ValidationError | String]?) -> void
      def initialize(index:, cells: EMPTY_CELLS, height: nil, hidden: false, custom_height: false, collapsed: false,
                     outline_level: nil, style_index: nil, unmapped_data: EMPTY_HASH, errors: nil)
        @index = index
        @cells = cells.freeze
        @height = height
        @hidden = hidden ? true : false
        @custom_height = custom_height ? true : false
        @collapsed = collapsed ? true : false
        @outline_level = outline_level
        @style_index = style_index
        @unmapped_data = unmapped_data
        @errors = (errors ? ValidationError.list(errors) : self.class.validate(index, cells)).freeze
        freeze
      end

      # Returns a new Row with specified attributes replaced.
      # A new index or new cells are validated again unless +errors:+ is given.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Elements::Row]
      # @api public
      #: (**untyped changes) -> Elements::Row
      def with(**changes)
        return super if !changes.key?(:index) && !changes.key?(:cells)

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
      #
      # @param col_index_or_range [Integer, String, Symbol, Range<Integer>, Range<String>, Range<Symbol>] Column index, column letter/Symbol, or column range.
      # @return [Elements::Cell, Array<Elements::Cell, nil>, nil] The cell of a column, or nil if the row has none there.
      #   For a range, a frozen Array with one entry for each column of the range, in column order, with nil for
      #   a column without a cell. A range without an end stops at the last column that has a cell.
      # @raise [ArgumentError] If a column index, or an end of a range, is negative.
      # @api public
      #: (Integer | String | Symbol col_index_or_range) -> Elements::Cell?
      #: (Range[Integer?] | Range[String?] | Range[Symbol?] col_index_or_range) -> Array[Elements::Cell?]
      def [](col_index_or_range)
        case col_index_or_range
        when Range
          Cell._slice_row_cells(cells, col_index_or_range)
        when Integer
          raise ArgumentError, "Negative column index #{col_index_or_range} in Row#[]" if col_index_or_range.negative?

          cell_at(col_index_or_range)
        else
          cell_at(col_index_or_range)
        end
      end

      # Returns a new Row with missing cells padded up to max_column (or maximum cell column index if nil).
      #
      # @param max_column [Integer, nil] Maximum 0-based column index to pad up to.
      # @return [Elements::Row]
      # @api public
      #: (?max_column: Integer?) -> Elements::Row
      def padded(max_column: nil)
        return self if cells.empty?

        max_c = max_column || (cells.map(&:column_index).max || 0)
        return self if max_column.nil? && cells.size == max_c + 1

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
        }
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
      # @return [Enumerator, void]
      # @api public
      #: () { (Elements::Cell) -> void } -> void
      #: () -> Enumerator[Elements::Cell, void]
      def each(&)
        return to_enum(:each) unless block_given?

        cells.each(&)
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
      # @return [Enumerator, void]
      # @api public
      #: () { (Elements::Cell) -> void } -> void
      #: () -> Enumerator[Elements::Cell, void]
      def each_cell(&)
        return to_enum(:each_cell) unless block_given?

        cells.each(&)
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
        return [] if cells.empty?

        max_col = cells.max_by(&:column_index)&.column_index || 0
        result = Array.new(max_col + 1)
        cells.each do |c|
          result[c.column_index] = type_cast ? c.typed_value : c.value
        end
        result
      end

      # Returns unparsed raw cell values as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def raw_values
        return [] if cells.empty?

        max_col = cells.max_by(&:column_index).column_index
        result = Array.new(max_col + 1)
        cells.each { |c| result[c.column_index] = c.raw_value }
        result
      end

      # Returns formatted string representations of cell values as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def formatted_values
        return [] if cells.empty?

        max_col = cells.max_by(&:column_index).column_index
        result = Array.new(max_col + 1)
        cells.each { |c| result[c.column_index] = c.formatted_value }
        result
      end

      # Returns formula expressions without leading '=' as an Array (sparse columns get nil).
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def formula_expressions
        return [] if cells.empty?

        max_col = cells.max_by(&:column_index).column_index
        result = Array.new(max_col + 1)
        cells.each { |c| result[c.column_index] = c.formula_expression }
        result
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
        }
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
