# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Streaming row implementation that parses cells on-demand / lazily.
  # Provides O(1) memory consumption even for rows with tens of thousands of columns.
  #
  # @example Streaming cells one-by-one (O(1) memory)
  #   row.each_cell do |cell|
  #     puts "#{cell.ref}: #{cell.value}"
  #   end
  #
  # @example Random access or the row's values (cached on-demand)
  #   cell = row[0]
  #   values = row.values
  #
  # @api public
  class StreamRow
    [Enumerable].each { |m| include m }

    # 0-based row index.
    attr_reader :index #: Integer
    # Explicit row height in points, or nil when using default height.
    attr_reader :height #: (Float | Integer)?
    # Row outline/grouping level (0..7), or nil when ungrouped.
    attr_reader :outline_level #: Integer?
    # 0-based row style index, or nil when unstyled.
    attr_reader :style_index #: Integer?

    # @param index [Integer] 0-based row index.
    # @param xml_bytes [String] Raw ASCII-8BIT XML bytes.
    # @param from [Integer] Byte offset where cells start.
    # @param to [Integer] Byte offset where cells end.
    # @param shared_strings [Array<String>] Shared strings table.
    # @param prefix [String] XML namespace prefix (e.g. "x:" or "").
    # @param height [Float, Integer, nil] Row height in points.
    # @param hidden [Boolean] Whether the row is hidden.
    # @param custom_height [Boolean] Whether custom height is set.
    # @param collapsed [Boolean] Whether the row is collapsed.
    # @param outline_level [Integer, nil] Grouping/outline level.
    # @param style_index [Integer, nil] Style index.
    # @param styles [Elements::Styles, Hash, nil] Optional parsed styles.
    # @param date1904 [Boolean] Whether the 1904 date system is active.
    # @param pad_empty_cells [Boolean] Whether missing cells in this row are padded.
    # @param shared_formulas [Hash{Integer => Hash}, nil] Sheet shared formula masters table.
    # @param type_cast [Boolean] Whether to coerce formatted date/time serials into Date/Time values.
    # @api private
    #: (index: Integer, xml_bytes: String, from: Integer, to: Integer, shared_strings: Array[String], ?prefix: String, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool, ?collapsed: bool, ?outline_level: Integer | nil, ?style_index: Integer | nil, ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?date1904: bool, ?pad_empty_cells: bool, ?shared_formulas: Hash[Integer, Hash[Symbol, untyped]]?, ?type_cast: bool) -> void
    def initialize(index:, xml_bytes:, from:, to:, shared_strings:, prefix: "", height: nil, hidden: false,
                   custom_height: false, collapsed: false, outline_level: nil, style_index: nil, styles: nil, date1904: false, pad_empty_cells: false, shared_formulas: nil, type_cast: false)
      @index = index
      @xml = xml_bytes.encoding == Encoding::BINARY ? xml_bytes : xml_bytes.b
      @from = from
      @to = to
      @shared_strings = shared_strings
      @prefix = prefix
      @height = height
      @hidden = hidden
      @custom_height = custom_height
      @collapsed = collapsed
      @outline_level = outline_level
      @style_index = style_index
      @styles = styles
      @date1904 = date1904 ? true : false
      @pad_empty_cells = pad_empty_cells ? true : false
      @shared_formulas = shared_formulas
      @type_cast = type_cast ? true : false
      @cells = nil
    end

    # @api private
    # rubocop:disable Style/OptionalBooleanParameter
    def self.fast_create(index, xml_bytes, from, to, shared_strings, prefix = "", height = nil, hidden = false, custom_height = false, outline_level = nil, style_index = nil, styles = nil, date1904 = false, collapsed = false, pad_empty_cells = false, shared_formulas = nil, type_cast = false)
      allocate.__send__(:init_fast, index, xml_bytes, from, to, shared_strings, prefix, height, hidden, custom_height, outline_level, style_index, styles, date1904, collapsed, pad_empty_cells, shared_formulas, type_cast)
    end
    # rubocop:enable Style/OptionalBooleanParameter

    # Assigns instance variables directly in the same order as #initialize for fast_create.
    # @api private
    def init_fast(index, xml_bytes, from, to, shared_strings, prefix, height, hidden, custom_height, outline_level, style_index, styles, date1904, collapsed, pad_empty_cells, shared_formulas, type_cast)
      @index = index
      @xml = xml_bytes.encoding == Encoding::BINARY ? xml_bytes : xml_bytes.b
      @from = from
      @to = to
      @shared_strings = shared_strings
      @prefix = prefix
      @height = height
      @hidden = hidden
      @custom_height = custom_height
      @collapsed = collapsed
      @outline_level = outline_level
      @style_index = style_index
      @styles = styles
      @date1904 = date1904 ? true : false
      @pad_empty_cells = pad_empty_cells ? true : false
      @shared_formulas = shared_formulas
      @type_cast = type_cast ? true : false
      @cells = nil
      self
    end
    private :init_fast

    # Returns whether the row is hidden.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def hidden?
      @hidden == true
    end

    # Returns whether the row is collapsed.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def collapsed?
      @collapsed == true
    end

    # Returns whether custom height is set.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def custom_height?
      @custom_height == true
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
        index: @index,
        cells: cells,
        values: values,
        height: @height,
        hidden: @hidden,
        custom_height: @custom_height,
        collapsed: @collapsed,
        outline_level: @outline_level,
        style_index: @style_index
      }.freeze
    end

    # Returns a frozen Hash of row attributes.
    #
    # @return [Hash{Symbol => Object}]
    # @api public
    #: () -> Hash[Symbol, untyped]
    def attributes
      h = {
        index: @index,
        height: @height,
        hidden: @hidden,
        custom_height: @custom_height,
        collapsed: @collapsed,
        outline_level: @outline_level
      }
      h[:style_index] = @style_index if @style_index
      h.freeze
    end

    # Returns whether the row uses the 1904 date system.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def date1904?
      @date1904 ? true : false
    end

    # Returns whether missing cells in this row are padded.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. The row is padded when +pad_empty_cells: true+ was passed to the method that yielded it.
    # @api public
    #: () -> bool
    def pad_empty_cells?
      Deprecation.warn("StreamRow#pad_empty_cells? is deprecated and will be removed in 0.4.0; pass pad_empty_cells: to each, each_row, each_cell, or each_row_values of the sheet.")
      @pad_empty_cells ? true : false
    end

    # Iterate over cells in this streaming row one by one.
    #
    # @yield [cell]
    # @yieldparam cell [Elements::Cell]
    # @return [Enumerator, void]
    # @api public
    #: () { (Elements::Cell) -> void } -> void
    #: () -> Enumerator[Elements::Cell, void]
    def each_cell(&block)
      return enum_for(:each_cell) unless block

      if @cells || @pad_empty_cells
        cells.each(&block)
      elsif @type_cast
        Ooxml::WorksheetParser.fast_scan_cells_direct(@xml, @from, @to, @shared_strings, @index, @prefix, @styles, @date1904, @shared_formulas) do |c|
          tv = c.typed_value
          block.call(tv.equal?(c.value) ? c : c.with(value: tv, formula: c.formula, raw_value: c.raw_value))
        end
      else
        Ooxml::WorksheetParser.fast_scan_cells_direct(@xml, @from, @to, @shared_strings, @index, @prefix, @styles, @date1904, @shared_formulas, &block)
      end
    end

    # Iterate over cells in this streaming row.
    #
    # @yield [cell]
    # @yieldparam cell [Elements::Cell]
    # @return [Enumerator, void]
    # @api public
    #: () { (Elements::Cell) -> void } -> void
    #: () -> Enumerator[Elements::Cell, void]
    def each(&)
      each_cell(&)
    end

    # Returns all cells as an Array. Cached on first access.
    #
    # @return [Array<Elements::Cell>]
    # @api public
    #: () -> Array[Elements::Cell]
    def cells
      @cells ||= begin
        arr = []
        Ooxml::WorksheetParser.fast_scan_cells_direct(@xml, @from, @to, @shared_strings, @index, @prefix, @styles, @date1904, @shared_formulas) do |c|
          arr << c
        end
        if @pad_empty_cells && !arr.empty?
          max_col = arr.map(&:column_index).max || 0
          if arr.size < max_col + 1
            cell_map = {}
            arr.each { |c| cell_map[c.column_index] = c }
            padded = Array.new(max_col + 1)
            (0..max_col).each do |c_idx|
              padded[c_idx] = cell_map[c_idx] || Elements::Cell.fast_create(@index, c_idx, nil, nil, nil, nil, nil, @date1904)
            end
            arr = padded
          end
        end
        if @type_cast
          arr.map! do |c|
            tv = c.typed_value
            tv.equal?(c.value) ? c : c.with(value: tv, formula: c.formula, raw_value: c.raw_value)
          end
        end
        arr.freeze
      end
    end

    # Access a cell by 0-based column index, column letter/Symbol, or column range.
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
        Elements::Cell._slice_row_cells(cells, col_index_or_range)
      when Integer
        col_index_or_range.negative? ? Elements::Cell._cell_from_end(cells, col_index_or_range) : cell_at(col_index_or_range)
      else
        cell_at(col_index_or_range)
      end
    end

    # Access a cell by 0-based column index or column letter/Symbol.
    #
    # @param col_index [Integer, String, Symbol] 0-based column index or column letter/Symbol.
    # @return [Elements::Cell, nil]
    # @api public
    #: (Integer | String | Symbol col_index) -> Elements::Cell?
    def cell_at(col_index)
      col = col_index.is_a?(Integer) ? col_index : Elements::Cell._column_index(col_index)
      return nil unless col

      cells.find { |c| c.column_index == col }
    end

    # Returns cell values as an Array (sparse columns get nil).
    #
    # @param type_cast [Boolean, nil] Whether to coerce date/time serial numbers into Date/Time instances.
    #   Until 0.4.0, a row of a sheet read with the deprecated +type_cast: true+ coerces them when this is omitted.
    # @return [Array<Object>]
    # @api public
    #: (?type_cast: bool?) -> Array[untyped]
    def values(type_cast: nil)
      cast = type_cast.nil? ? @type_cast : type_cast
      if @cells
        values_from_cells(cast).freeze
      else
        Ooxml::WorksheetParser.fast_scan_row_values(@xml, @from, @to, @shared_strings, @styles, @date1904, type_cast: cast)
      end
    end

    # Convert row cells to an Array of raw string values (sparse columns get nil).
    # The row keeps the cells it reads for this, as {#cells} does.
    #
    # @return [Array<String, nil>]
    # @api public
    #: () -> Array[String?]
    def raw_values
      arr = []
      cells.each { |cell| arr[cell.column_index] = cell.raw_value }
      arr.freeze
    end

    # Convert row cells to an Array of formatted string representations (sparse columns get nil).
    # The row keeps the cells it reads for this, as {#cells} does.
    #
    # @return [Array<String, nil>]
    # @api public
    #: () -> Array[String?]
    def formatted_values
      arr = []
      cells.each { |cell| arr[cell.column_index] = cell.formatted_value }
      arr.freeze
    end

    # Convert row cells to an Array of formula expressions without leading '=' (sparse columns get nil).
    # The row keeps the cells it reads for this, as {#cells} does.
    #
    # @return [Array<String, nil>]
    # @api public
    #: () -> Array[String?]
    def formula_expressions
      arr = []
      cells.each { |cell| arr[cell.column_index] = cell.formula_expression }
      arr.freeze
    end

    # Returns whether the row is valid according to OOXML specifications.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def valid?
      true
    end

    # Returns whether the row contains no cell values (or all cell values are nil or empty strings).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def empty?
      vals = values
      return true if vals.empty?

      vals.all? { |v| v.nil? || (v.is_a?(String) && v.empty?) }
    end

    # Unmapped metadata for compatibility with Elements::Row.
    #
    # @return [Hash]
    # @api public
    #: () -> Hash[untyped, untyped]
    def unmapped_data
      Elements::EMPTY_HASH
    end

    # Validation errors for compatibility with Elements::Row.
    #
    # @return [Array<Elements::ValidationError>]
    # @api public
    #: () -> Array[Elements::ValidationError]
    def errors
      Elements::EMPTY_ERRORS
    end

    # Returns the number of raw cell elements present in this row's XML slice,
    # excluding synthetic placeholders added when pad_empty_cells is enabled.
    #
    # @return [Integer]
    # @api private
    #: () -> Integer
    def raw_cell_count
      Ooxml::WorksheetParser.count_row_cells(@xml, @from, @to)
    end

    # Converts this row into a Hash matching {Elements::Row#to_h}.
    #
    # @return [Hash{Symbol => Object}]
    # @api public
    #: () -> Hash[Symbol, untyped]
    def to_h
      {
        index: @index,
        cells: cells,
        height: @height,
        hidden: hidden?,
        custom_height: custom_height?,
        collapsed: collapsed?,
        outline_level: @outline_level,
        style_index: @style_index
      }.freeze
    end

    # Human-readable representation.
    #
    # @return [String]
    # @api public
    #: () -> String
    def inspect
      "#<#{self.class.name} index=#{index} height=#{height.inspect} hidden=#{@hidden}>"
    end

    private

    #: (bool) -> Array[untyped]
    def values_from_cells(type_cast)
      return [] if @cells.nil? || @cells.empty?

      max_col = @cells.map(&:column_index).max || 0
      arr = Array.new(max_col + 1)
      @cells.each do |c|
        val = c.value
        if type_cast && val.is_a?(Numeric)
          fmt_type = if c.style_index && @styles
                       NumberFormatter._format_type_for(c.style_index, @styles)
                     elsif c.number_format
                       NumberFormatter.format_type(c.number_format)
                     end
          begin
            case fmt_type
            when :date
              val = Ooxml::Utils.serial_to_date(val, date1904: @date1904)
            when :datetime, :time
              val = Ooxml::Utils.serial_to_datetime(val, date1904: @date1904)
            end
          rescue StandardError
            # Keep val numeric on failure
          end
        end
        arr[c.column_index] = val
      end
      arr
    end
  end
end
