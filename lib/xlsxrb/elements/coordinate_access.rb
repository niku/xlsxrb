# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # The 0-based bounds of the cell range in a worksheet's dimension (<dimension ref="A1:C5"/>).
    #
    # @example
    #   bounds = sheet.dimension_bounds
    #   bounds.min_row    #=> 0
    #   bounds.max_column #=> 2
    #   bounds.to_h       #=> { min_row: 0, max_row: 4, min_column: 0, max_column: 2 }
    #
    # @api public
    class DimensionBounds
      include MetadataRecord

      value_attributes :min_row, :max_row, :min_column, :max_column

      # 0-based index of the first row.
      attr_reader :min_row #: Integer
      # 0-based index of the last row.
      attr_reader :max_row #: Integer
      # 0-based index of the first column.
      attr_reader :min_column #: Integer
      # 0-based index of the last column.
      attr_reader :max_column #: Integer

      #: (?min_row: Integer, ?max_row: Integer, ?min_column: Integer, ?max_column: Integer) -> void
      def initialize(min_row: 0, max_row: 0, min_column: 0, max_column: 0)
        @min_row = min_row
        @max_row = max_row
        @min_column = min_column
        @max_column = max_column
        freeze
      end
    end

    # Mixin providing coordinate-based and random-access cell/row lookups
    # for in-memory worksheet structures.
    #
    # Expects the including class to provide a `#rows` method returning an `Array<Elements::Row>`.
    #
    # @api public
    module CoordinateAccess
      # Returns all cells ordered by row and column index.
      #
      # @return [Array<Elements::Cell>]
      # @api public
      #: () -> Array[Elements::Cell]
      def cells
        _cells_hash.values.sort_by { |c| [c.row_index, c.column_index] }.freeze
      end

      # Access a cell by Excel-style reference (e.g. "A1") or 0-based coordinate indices (row, col).
      #
      # @example Coordinate string
      #   sheet["A1"] #=> #<Elements::Cell value="Hello">
      #   sheet["$A$1"] #=> #<Elements::Cell value="Hello">
      #
      # @example Row and column indices (0-based)
      #   sheet[0, 0] #=> #<Elements::Cell value="Hello">
      #   sheet[0, "A"] #=> #<Elements::Cell value="Hello">
      #
      # @example Indices counted from the end
      #   sheet[-1, 0]  #=> The cell of column A in the last row
      #   sheet[-1, -1] #=> The last cell of the last row
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1" or :A1) or 0-based row index.
      #   The markers of an absolute reference are ignored: "$A$1" is the cell that "A1" is.
      #   A row that is given with a column is an Integer. Anything else, for which no row is found, is
      #   deprecated and will raise ArgumentError in version 0.4.0.
      # @param col [Integer, String, Symbol, nil] 0-based column index or column letter, given with a row index.
      # @return [Elements::Cell, nil] The cell, or nil if the sheet holds no cell there.
      #   A negative index counts from the end, as a negative index of Array#[] does. A negative row index
      #   is relative to one past the last row index that has a row, so that -1 is the last row and -2 is
      #   the row index before it, whether or not the sheet has a row there. A negative column index is
      #   relative to one past the column index of the last cell of that row, as in {Elements::Row#[]}.
      #   An index that reaches before the first row or column returns nil.
      # @raise [ArgumentError] If a row index is given without a column (use {#row_at} for a row),
      #   or if the reference is not a cell reference.
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Cell?
      def [](ref_or_row, col = nil)
        if col
          Deprecation.warn("Worksheet#[] takes an Integer row index with a column, got #{ref_or_row.inspect}. Another row will raise ArgumentError in version 0.4.0.") unless ref_or_row.instance_of?(Integer)
          row = _row_from(ref_or_row)
          return nil unless row

          # Row#[] counts a negative Integer from the end; a column of another kind is the row's to take or reject.
          col.instance_of?(Integer) ? row[col] : row.cell_at(col)
        elsif ref_or_row.instance_of?(Integer)
          raise ArgumentError, "Worksheet#[] takes a cell reference or a row and a column; use row_at(#{ref_or_row}) for a row"
        else
          key = DslHelpers.relative_reference(ref_or_row.to_s.upcase)
          raise ArgumentError, "Invalid cell reference #{ref_or_row.inspect} in Worksheet#[]" unless Cell._parse_ref(key)

          _cells_hash[key]
        end
      end

      # Returns the row at the given 0-based index, or nil.
      #
      # @param index [Integer] 0-based row index.
      # @return [Elements::Row, nil]
      # @api public
      #: (Integer index) -> Elements::Row?
      def row_at(index)
        rows.find { |r| r.index == index }
      end

      # Returns the first row in the sheet, or nil.
      #
      # @return [Elements::Row, nil]
      # @api public
      #: () -> Elements::Row?
      def first_row
        rows.min_by(&:index)
      end

      # Returns the last row in the sheet, or nil.
      #
      # @return [Elements::Row, nil]
      # @api public
      #: () -> Elements::Row?
      def last_row
        rows.max_by(&:index)
      end

      # Returns the 0-based bounds of the dimension ref, or nil when there is no ref or it is not a cell range.
      #
      # @example
      #   sheet.dimension_bounds.to_h #=> { min_row: 0, max_row: 4, min_column: 0, max_column: 2 }
      #
      # @return [Elements::DimensionBounds, nil]
      # @api public
      #: () -> Elements::DimensionBounds?
      def dimension_bounds
        return nil unless respond_to?(:dimension)

        ref = dimension
        return nil unless ref

        parts = ref.split(":")
        return nil unless [1, 2].include?(parts.size)

        ref1, ref2 = parts
        first_coords = Cell._parse_ref(ref1)
        return nil unless first_coords

        last_coords = ref2 ? Cell._parse_ref(ref2) : first_coords
        return nil unless last_coords

        min_r, min_c = first_coords
        max_r, max_c = last_coords

        DimensionBounds.new(min_row: min_r, max_row: max_r, min_column: min_c, max_column: max_c)
      end

      # Returns the 0-based range of rows containing data, or nil.
      #
      # @example
      #   sheet.row_range #=> 0..9
      #
      # @return [Range<Integer>, nil]
      # @api public
      #: () -> Range[Integer]?
      def row_range
        r_first = first_row&.index
        r_last = last_row&.index
        return nil unless r_first && r_last

        (r_first..r_last)
      end

      # Returns the 0-based range of columns containing data, or nil.
      #
      # @example
      #   sheet.column_range #=> 0..4
      #
      # @return [Range<Integer>, nil]
      # @api public
      #: () -> Range[Integer]?
      def column_range
        indices = [] #: Array[Integer]
        rows.each do |r|
          r.cells.each do |c|
            indices << c.column_index
          end
        end
        return nil if indices.empty?

        (indices.min..indices.max)
      end

      private

      # Returns the row at +index+. A negative Integer counts from one past the last row index that has a row.
      #: (untyped index) -> Elements::Row?
      def _row_from(index)
        return row_at(index) unless index.instance_of?(Integer) && index.negative?

        index += last_row&.index.to_i + 1
        row_at(index) unless index.negative?
      end

      # Returns a Hash mapping Excel cell references (e.g. "A1") to Cell objects.
      #: () -> Hash[String, Elements::Cell]
      def _cells_hash
        h = {}
        rows.each do |r|
          r.cells.each do |c|
            ref = "#{Cell._column_letter(c.column_index)}#{c.row_index + 1}"
            h[ref] = c
          end
        end
        h
      end
    end
  end
end
