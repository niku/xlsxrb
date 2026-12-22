# frozen_string_literal: true

# rbs_inline: enabled

require "pathname"
require "unicode_normalize/normalize"
require_relative "elements/cell"
require_relative "ooxml/utils"

module Xlsxrb
  # Internal helper module for normalizing and validating DSL arguments
  # shared between {WorksheetBuilder} (in-memory) and {StreamWriter} (streaming).
  #
  # @api private
  module DslHelpers
    # Validates a single A1 cell reference (e.g. "A1", "XFD1048576") against Excel bounds.
    #
    # @param ref [Object] Cell reference to validate.
    # @param context [String] Calling API name for error messages.
    # @return [String] The validated reference string.
    # @raise [ArgumentError] If +ref+ is not a valid in-bounds A1 cell reference.
    #: (untyped ref, context: String) -> String
    def self.validate_cell_ref!(ref, context:)
      raise ArgumentError, "Invalid #{context} cell reference: #{ref.inspect}" unless ref.is_a?(String)

      coords = Elements::Cell._parse_ref(ref)
      raise ArgumentError, "Invalid #{context} cell reference: #{ref.inspect}" unless coords && Elements::Cell.valid_coordinates?(coords[0], coords[1])

      ref
    end

    # Validates a single A1 cell reference or range (e.g. "A1" or "A1:B10") against Excel bounds.
    #
    # @param range [Object] Cell reference or range to validate.
    # @param context [String] Calling API name for error messages.
    # @return [String] The validated range string.
    # @raise [ArgumentError] If +range+ is not a valid in-bounds A1 cell reference or range.
    #: (untyped range, context: String) -> String
    def self.validate_cell_range!(range, context:)
      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" unless range.is_a?(String)

      parts = range.split(":", -1)
      valid_parts = [1, 2].include?(parts.size) && parts.all? do |part|
        coords = Elements::Cell._parse_ref(part)
        coords && Elements::Cell.valid_coordinates?(coords[0], coords[1])
      end
      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" unless valid_parts

      range
    end

    # Validates a space-separated sequence of A1 cell references or ranges (ST_Sqref).
    #
    # @param sqref [Object] Sqref string to validate.
    # @param context [String] Calling API name for error messages.
    # @return [String] The validated sqref string.
    # @raise [ArgumentError] If +sqref+ is empty or contains any invalid token.
    #: (untyped sqref, context: String) -> String
    def self.validate_sqref!(sqref, context:)
      raise ArgumentError, "Invalid #{context} sqref: #{sqref.inspect}" unless sqref.is_a?(String)

      tokens = sqref.split
      raise ArgumentError, "Invalid #{context} sqref: #{sqref.inspect}" if tokens.empty?

      tokens.each { |token| validate_cell_range!(token, context: context) }
      sqref
    end

    # Validates a hyperlink defines at least one non-empty target (url or location).
    #
    # @param url [Object] Target external URL.
    # @param location [Object] Internal sheet location.
    # @return [void]
    # @raise [ArgumentError] If both targets are nil or either is an empty String.
    #: (untyped url, untyped location) -> void
    def self.validate_hyperlink_target!(url, location)
      raise ArgumentError, "hyperlink url must be a non-empty String" if url == ""
      raise ArgumentError, "hyperlink location must be a non-empty String" if location == ""
      raise ArgumentError, "hyperlink requires url or location:" if url.nil? && location.nil?
    end

    # Validates a print area string (one or more comma-separated A1 ranges, optional '$' markers).
    #
    # @param range [Object]
    # @param context [String]
    # @return [String]
    # @raise [ArgumentError]
    #: (untyped range, ?context: String) -> String
    def self.validate_print_area!(range, context: "print_area")
      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" unless range.is_a?(String)

      segments = range.split(",", -1)
      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" if segments.empty?

      segments.each do |segment|
        cleaned = segment.strip.delete("$")
        validate_cell_range!(cleaned, context: context)
      end
      range
    end

    # Validates a pivot table source range (plain A1 range or 'Sheet'!$A$1:$B$4).
    #
    # @param source_ref [Object]
    # @return [String]
    # @raise [ArgumentError]
    #: (untyped source_ref) -> String
    def self.validate_pivot_source_ref!(source_ref)
      raise ArgumentError, "Invalid pivot_table source_ref: #{source_ref.inspect}" unless source_ref.is_a?(String)

      bang = source_ref.rindex("!")
      if bang
        sheet_part = source_ref[0...bang]
        range_part = source_ref[(bang + 1)..]
        raise ArgumentError, "Invalid pivot_table source_ref: #{source_ref.inspect}" if sheet_part.nil? || sheet_part.empty? || range_part.nil? || range_part.empty?

        validate_cell_range!(range_part.delete("$"), context: "pivot_table source_ref")
      else
        validate_cell_range!(source_ref.delete("$"), context: "pivot_table source_ref")
      end
      source_ref
    end

    # Validates two-cell drawing anchor coordinates and optional EMU offsets.
    #
    # @raise [ArgumentError] If coordinates are negative, non-Integer, or inverted (from > to).
    #: (from_column: untyped, from_row: untyped, to_column: untyped, to_row: untyped, context: String, ?from_column_offset: untyped, ?from_row_offset: untyped, ?to_column_offset: untyped, ?to_row_offset: untyped) -> void
    def self.validate_drawing_anchor!(from_column:, from_row:, to_column:, to_row:, context:, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil)
      { from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row }.each do |name, val|
        next if val.nil? && name.start_with?("to_")

        raise ArgumentError, "Invalid #{context} #{name}: #{val.inspect} (expected non-negative Integer)" unless val.is_a?(Integer) && val >= 0

        if name.end_with?("_column") && val >= Xlsxrb::MAX_COLUMN
          raise ArgumentError, "Invalid #{context} #{name}: #{val} exceeds Excel limit of #{Xlsxrb::MAX_COLUMN} columns"
        elsif name.end_with?("_row") && val >= Xlsxrb::MAX_ROW
          raise ArgumentError, "Invalid #{context} #{name}: #{val} exceeds Excel limit of #{Xlsxrb::MAX_ROW} rows"
        end
      end
      raise ArgumentError, "Invalid #{context} anchor: to_column (#{to_column}) must be >= from_column (#{from_column})" if to_column && from_column && to_column < from_column
      raise ArgumentError, "Invalid #{context} anchor: to_row (#{to_row}) must be >= from_row (#{from_row})" if to_row && from_row && to_row < from_row

      { from_column_offset: from_column_offset, from_row_offset: from_row_offset, to_column_offset: to_column_offset, to_row_offset: to_row_offset }.each do |name, val|
        next if val.nil?

        raise ArgumentError, "Invalid #{context} #{name}: #{val.inspect} (expected non-negative Integer)" unless val.is_a?(Integer) && val >= 0
      end
    end

    # Validates sort_state range and condition references.
    #
    # @api private
    #: (untyped ref, untyped conditions) -> void
    def self.validate_sort_state_refs!(ref, conditions)
      validate_cell_range!(ref, context: "sort_state") unless ref.nil?
      return unless conditions.is_a?(Array)

      conditions.each do |cond|
        cond_ref = if cond.is_a?(Hash)
                     cond[:ref]
                   elsif cond.respond_to?(:ref)
                     cond.ref
                   end
        validate_cell_range!(cond_ref, context: "sort_state condition") unless cond_ref.nil?
      end
    end

    # Validates sparkline location references inside a sparkline_group sparklines array.
    #
    # @api private
    #: (untyped sparklines) -> void
    def self.validate_sparkline_refs!(sparklines)
      return unless sparklines.is_a?(Array)

      sparklines.each do |sp|
        sqref = if sp.is_a?(Hash)
                  sp[:sqref]
                elsif sp.respond_to?(:sqref)
                  sp.sqref
                end
        validate_sqref!(sqref, context: "sparkline_group") unless sqref.nil?
      end
    end

    # Validates selection active_cell and sqref references.
    #
    # @api private
    #: (untyped active_cell, untyped sqref) -> void
    def self.validate_selection_refs!(active_cell, sqref)
      validate_cell_ref!(active_cell, context: "selection active_cell") unless active_cell.nil?
      validate_sqref!(sqref, context: "selection") unless sqref.nil?
    end

    # Parses a merge range string into 0-based [r1, c1, r2, c2] bounds, or nil if invalid or inverted.
    #
    # @param range [Object] Cell or range reference (e.g. "A1:B2").
    # @return [Array(Integer, Integer, Integer, Integer), nil]
    #: (untyped range) -> [Integer, Integer, Integer, Integer]?
    def self.parse_merge_bounds(range)
      return nil unless range.is_a?(String)

      parts = range.split(":", -1)
      return nil unless [1, 2].include?(parts.size)

      c1 = Elements::Cell._parse_ref(parts[0])
      return nil unless c1 && Elements::Cell.valid_coordinates?(c1[0], c1[1])

      if parts.size == 1
        [c1[0], c1[1], c1[0], c1[1]]
      else
        c2 = Elements::Cell._parse_ref(parts[1])
        return nil unless c2 && Elements::Cell.valid_coordinates?(c2[0], c2[1])
        return nil if c1[0] > c2[0] || c1[1] > c2[1]

        [c1[0], c1[1], c2[0], c2[1]]
      end
    end

    # Returns true when two 0-based [r1, c1, r2, c2] rectangles share at least one cell.
    #
    # @param first [Array(Integer, Integer, Integer, Integer)]
    # @param second [Array(Integer, Integer, Integer, Integer)]
    # @return [Boolean]
    #: ([Integer, Integer, Integer, Integer] first, [Integer, Integer, Integer, Integer] second) -> bool
    def self.ranges_overlap?(first, second)
      top1, left1, bottom1, right1 = first
      top2, left2, bottom2, right2 = second
      !(bottom1 < top2 || top1 > bottom2 || right1 < left2 || left1 > right2)
    end

    # 2D R-tree spatial index for disjoint 0-based [r1, c1, r2, c2] rectangles.
    # Avoids O(N^2) overlap checks across small, large (e.g. 18x18), tall, wide,
    # and mixed full-column merge layouts during build, stream write, and Workbook#valid?.
    #
    # @api private
    class MergeRangeIndex
      MAX_ENTRIES = 16
      MIN_ENTRIES = 8
      private_constant :MAX_ENTRIES, :MIN_ENTRIES

      # @api private
      class Node # :nodoc:
        attr_accessor :leaf, :min_row, :min_col, :max_row, :max_col, :entries

        #: (bool leaf) -> void
        def initialize(leaf)
          @leaf = leaf
          @min_row = 0
          @min_col = 0
          @max_row = 0
          @max_col = 0
          @entries = [] #: Array[untyped]
        end

        #: (Integer row1, Integer col1, Integer row2, Integer col2) -> void
        def expand(row1, col1, row2, col2)
          if @entries.empty?
            @min_row = row1
            @min_col = col1
            @max_row = row2
            @max_col = col2
          else
            @min_row = row1 if row1 < @min_row
            @min_col = col1 if col1 < @min_col
            @max_row = row2 if row2 > @max_row
            @max_col = col2 if col2 > @max_col
          end
        end

        #: () -> void
        def recompute_bounds!
          return if @entries.empty?

          first = @entries[0]
          if @leaf
            min_r = first[0]
            min_c = first[1]
            max_r = first[2]
            max_c = first[3]
            @entries.each do |entry|
              min_r = entry[0] if entry[0] < min_r
              min_c = entry[1] if entry[1] < min_c
              max_r = entry[2] if entry[2] > max_r
              max_c = entry[3] if entry[3] > max_c
            end
          else
            min_r = first.min_row
            min_c = first.min_col
            max_r = first.max_row
            max_c = first.max_col
            @entries.each do |child|
              min_r = child.min_row if child.min_row < min_r
              min_c = child.min_col if child.min_col < min_c
              max_r = child.max_row if child.max_row > max_r
              max_c = child.max_col if child.max_col > max_c
            end
          end
          @min_row = min_r
          @min_col = min_c
          @max_row = max_r
          @max_col = max_c
        end
      end

      #: () -> void
      def initialize
        @root = Node.new(true) #: Node
      end

      # Returns true if no rectangles have been indexed.
      #
      # @return [Boolean]
      #: () -> bool
      def empty?
        @root.entries.empty?
      end

      # Returns the first overlapping range string, or nil if +bounds+ is disjoint.
      #
      # @param bounds [Array(Integer, Integer, Integer, Integer)]
      # @return [String, nil]
      #: ([Integer, Integer, Integer, Integer] bounds) -> String?
      def find_overlap(bounds)
        return nil if @root.entries.empty?

        q_r1, q_c1, q_r2, q_c2 = bounds
        return nil if @root.max_row < q_r1 || @root.min_row > q_r2 || @root.max_col < q_c1 || @root.min_col > q_c2

        stack = [@root] #: Array[Node]
        until stack.empty?
          node = stack.pop
          next unless node
          next if node.max_row < q_r1 || node.min_row > q_r2 || node.max_col < q_c1 || node.min_col > q_c2

          if node.leaf
            node.entries.each do |entry|
              return entry[4] unless entry[2] < q_r1 || entry[0] > q_r2 || entry[3] < q_c1 || entry[1] > q_c2
            end
          else
            node.entries.each do |child|
              next if child.max_row < q_r1 || child.min_row > q_r2 || child.max_col < q_c1 || child.min_col > q_c2

              stack << child
            end
          end
        end
        nil
      end

      # Inserts a disjoint rectangle into the R-tree index.
      #
      # @param range [String]
      # @param bounds [Array(Integer, Integer, Integer, Integer)]
      # @return [void]
      #: (String range, [Integer, Integer, Integer, Integer] bounds) -> void
      def add(range, bounds)
        r1, c1, r2, c2 = bounds
        path = [] #: Array[Node]
        node = @root
        until node.leaf
          path << node
          node = choose_child(node, r1, c1, r2, c2)
        end
        node.expand(r1, c1, r2, c2)
        node.entries << [r1, c1, r2, c2, range]

        split_node = node.entries.size > MAX_ENTRIES ? split!(node) : nil
        until path.empty?
          parent = path.pop
          break unless parent

          if split_node
            parent.expand(split_node.min_row, split_node.min_col, split_node.max_row, split_node.max_col)
            parent.entries << split_node
            parent.recompute_bounds!
            split_node = parent.entries.size > MAX_ENTRIES ? split!(parent) : nil
          else
            parent.expand(r1, c1, r2, c2)
          end
        end

        if split_node
          new_root = Node.new(false)
          new_root.entries << @root << split_node
          new_root.recompute_bounds!
          @root = new_root
        end
        nil
      end

      # Raises ArgumentError if +range+ overlaps an indexed range, otherwise adds and returns +range+.
      #
      # @param range [String]
      # @param bounds [Array(Integer, Integer, Integer, Integer), nil]
      # @return [String]
      #: (String range, ?[Integer, Integer, Integer, Integer]? bounds) -> String
      def check_and_add!(range, bounds = nil)
        bounds ||= DslHelpers.parse_merge_bounds(range)
        return range unless bounds

        if (prev = find_overlap(bounds))
          raise ArgumentError, "Overlapping merged cell ranges: #{prev} and #{range}"
        end

        add(range, bounds)
        range
      end

      private

      #: (Node node, Integer row1, Integer col1, Integer row2, Integer col2) -> Node
      def choose_child(node, row1, col1, row2, col2)
        best = node.entries[0]
        best_enlarge = nil
        best_area = 0
        node.entries.each do |child|
          cmr = child.min_row
          cmc = child.min_col
          cxr = child.max_row
          cxc = child.max_col
          cur_area = (cxr - cmr + 1) * (cxc - cmc + 1)
          # rubocop:disable Style/MinMaxComparison
          nr1 = row1 < cmr ? row1 : cmr
          nc1 = col1 < cmc ? col1 : cmc
          nr2 = row2 > cxr ? row2 : cxr
          nc2 = col2 > cxc ? col2 : cxc
          # rubocop:enable Style/MinMaxComparison
          enlarge = ((nr2 - nr1 + 1) * (nc2 - nc1 + 1)) - cur_area
          next unless best_enlarge.nil? || enlarge < best_enlarge || (enlarge == best_enlarge && cur_area < best_area)

          best = child
          best_enlarge = enlarge
          best_area = cur_area
        end
        best
      end

      #: (Node node) -> Node
      def split!(node)
        is_leaf = node.leaf
        by_row = node.entries.sort_by { |item| is_leaf ? [item[0], item[2]] : [item.min_row, item.max_row] }
        by_col = node.entries.sort_by { |item| is_leaf ? [item[1], item[3]] : [item.min_col, item.max_col] }

        row_cost = split_area_sum(by_row, is_leaf)
        col_cost = split_area_sum(by_col, is_leaf)
        sorted = col_cost < row_cost ? by_col : by_row

        sibling = Node.new(is_leaf)
        node.entries = sorted.slice(0, MIN_ENTRIES) || []
        sibling.entries = sorted.slice(MIN_ENTRIES, sorted.size - MIN_ENTRIES) || []
        node.recompute_bounds!
        sibling.recompute_bounds!
        sibling
      end

      #: (Array[untyped] sorted, bool is_leaf) -> Integer
      def split_area_sum(sorted, is_leaf)
        group_area(sorted, 0, MIN_ENTRIES, is_leaf) + group_area(sorted, MIN_ENTRIES, sorted.size - MIN_ENTRIES, is_leaf)
      end

      #: (Array[untyped] items, Integer start_idx, Integer len, bool is_leaf) -> Integer
      def group_area(items, start_idx, len, is_leaf)
        first = items[start_idx]
        if is_leaf
          min_r = first[0]
          min_c = first[1]
          max_r = first[2]
          max_c = first[3]
          (start_idx + 1).upto(start_idx + len - 1) do |idx|
            entry = items[idx]
            min_r = entry[0] if entry[0] < min_r
            min_c = entry[1] if entry[1] < min_c
            max_r = entry[2] if entry[2] > max_r
            max_c = entry[3] if entry[3] > max_c
          end
        else
          min_r = first.min_row
          min_c = first.min_col
          max_r = first.max_row
          max_c = first.max_col
          (start_idx + 1).upto(start_idx + len - 1) do |idx|
            child = items[idx]
            min_r = child.min_row if child.min_row < min_r
            min_c = child.min_col if child.min_col < min_c
            max_r = child.max_row if child.max_row > max_r
            max_c = child.max_col if child.max_col > max_c
          end
        end
        (max_r - min_r + 1) * (max_c - min_c + 1)
      end
    end

    # Checks that +range+ does not overlap any existing merge range and returns the canonical range string.
    #
    # @param range [String]
    # @param existing_ranges [Array<String>]
    # @return [String]
    # @raise [ArgumentError] If +range+ overlaps any range in +existing_ranges+.
    #: (String range, Array[String] existing_ranges) -> String
    def self.check_merge_overlap!(range, existing_ranges)
      bounds = parse_merge_bounds(range)
      return range unless bounds

      existing_ranges.each do |prev|
        prev_bounds = parse_merge_bounds(prev)
        next unless prev_bounds && ranges_overlap?(prev_bounds, bounds)

        raise ArgumentError, "Overlapping merged cell ranges: #{prev} and #{range}"
      end
      range
    end

    # Validates that a table name or display name does not start with a digit,
    # contain whitespace, or resemble an in-bounds A1 cell reference.
    #
    # @param name [Object]
    # @param context [String]
    # @return [String]
    # @raise [ArgumentError]
    # @api private
    #: (untyped name, ?context: String) -> String
    def self.validate_table_name!(name, context: "table name")
      raise ArgumentError, "#{context} must be a non-empty String (got #{name.inspect})" unless name.is_a?(String) && !name.empty?
      raise ArgumentError, "#{context} #{name.inspect} must not start with a digit" if name.match?(/\A\d/)
      raise ArgumentError, "#{context} #{name.inspect} must not contain whitespace" if name.match?(/\s/)

      coords = Elements::Cell._parse_ref(name)
      raise ArgumentError, "#{context} #{name.inspect} must not resemble a cell reference" if coords && Elements::Cell.valid_coordinates?(coords[0], coords[1])

      name
    end

    # Validates that a defined name is a non-empty String that does not start with a digit
    # or contain whitespace (cell-reference-shaped defined names such as "A1" are allowed).
    #
    # @param name [Object]
    # @return [String]
    # @raise [ArgumentError]
    # @api private
    #: (untyped name) -> String
    def self.validate_defined_name!(name)
      raise ArgumentError, "defined name must be a non-empty String (got #{name.inspect})" unless name.is_a?(String) && !name.empty?
      raise ArgumentError, "defined name #{name.inspect} must not start with a digit" if name.match?(/\A\d/)
      raise ArgumentError, "defined name #{name.inspect} must not contain whitespace" if name.match?(/\s/)

      name
    end

    # Validates that the number of table columns matches the column width of +ref+.
    #
    # @param ref [String]
    # @param columns [Array]
    # @return [void]
    # @raise [ArgumentError] If +columns+ size does not equal the column span of +ref+.
    # @api private
    #: (untyped ref, untyped columns) -> void
    def self.validate_table_column_count!(ref, columns)
      return unless columns.is_a?(Array)

      _top, left, _bottom, right = parse_merge_bounds(ref)
      return unless left

      ref_width = right - left + 1
      return if columns.size == ref_width

      raise ArgumentError, "table columns count (#{columns.size}) does not match range #{ref.inspect} width (#{ref_width})"
    end

    # String#unicode_normalize caches results in a Hash that non-main Ractors cannot use, so the
    # name key reads the standard library's frozen (shareable) normalization tables directly.
    CANONICAL_DECOMPOSITIONS = UnicodeNormalize::DECOMPOSITION_TABLE #: Hash[String, String]
    COMBINING_CLASSES = UnicodeNormalize::CLASS_TABLE #: Hash[String, Integer]
    # The decimal digits of every script, as of Unicode 17, mapped to ASCII digits. They are listed
    # by the zero of each set because \p{Nd} knows only the digits of the running Ruby's Unicode
    # version. Sets that decompose to ASCII digits in every supported Ruby are left out.
    DECIMAL_DIGITS = [
      0x0660, 0x06F0, 0x07C0, 0x0966, 0x09E6, 0x0A66, 0x0AE6, 0x0B66, 0x0BE6, 0x0C66,
      0x0CE6, 0x0D66, 0x0DE6, 0x0E50, 0x0ED0, 0x0F20, 0x1040, 0x1090, 0x17E0, 0x1810,
      0x1946, 0x19D0, 0x1A80, 0x1A90, 0x1B50, 0x1BB0, 0x1C40, 0x1C50, 0xA620, 0xA8D0,
      0xA900, 0xA9D0, 0xA9F0, 0xAA50, 0xABF0, 0x104A0, 0x10D30, 0x10D40, 0x11066, 0x110F0,
      0x11136, 0x111D0, 0x112F0, 0x11450, 0x114D0, 0x11650, 0x116C0, 0x116D0, 0x116DA, 0x11730,
      0x118E0, 0x11950, 0x11BF0, 0x11C50, 0x11D50, 0x11DA0, 0x11DE0, 0x11F50, 0x16130, 0x16A60,
      0x16AC0, 0x16B50, 0x16D70, 0x1CCF0, 0x1E140, 0x1E2F0, 0x1E4F0, 0x1E5F1, 0x1E950
    ].flat_map { |zero| Array.new(10) { |value| [[zero + value].pack("U").freeze, value.to_s.freeze] } }.to_h.freeze #: Hash[String, String]
    # Compatibility characters that Excel keeps distinct from their decomposition: those that
    # decompose to Han, to several characters with a prolonged sound mark, to a spaced combining
    # mark, or to a high hamza, and four single characters.
    DISTINCT_COMPATIBILITY_FORMS = /\p{Han}|.\u30FC|\u30FC.|\A[ \u0640]\p{M}|\u0674/
    DISTINCT_COMPATIBILITY_CHARACTERS = /[\u1D4C\u2D6F\u309F\u30FF]/
    COMPATIBILITY_DECOMPOSITIONS = UnicodeNormalize::KOMPATIBLE_TABLE.reject do |char, decomposition|
      decomposition.match?(DISTINCT_COMPATIBILITY_FORMS) || char.match?(DISTINCT_COMPATIBILITY_CHARACTERS)
    end.merge(DECIMAL_DIGITS).freeze #: Hash[String, String]
    # Precomposed Hangul syllables, which decompose by arithmetic rather than by table.
    HANGUL_SYLLABLES = /[\uAC00-\uD7A3]/
    COMBINING_MARKS = /\p{M}{2,}/
    # Characters Excel ignores: format characters, Hangul fillers, and variation selectors.
    IGNORED_CHARACTERS = /[\p{Cf}\u034F\u3164\uFFA0\uFE00-\uFE0F]/
    # Negative and dingbat circled digits and the ideographic zero, which have no decomposition.
    OTHER_DIGITS = "\u3007\u24FF\u24F5-\u24FD\u2776-\u277E\u2780-\u2788\u278A-\u2792"
    # A decomposed kana and the prolonged sound mark or iteration mark of its kana type that repeats it.
    KANA_REPETITIONS = /
      [\u3041-\u3096\u30A1-\u30FA][\u3099\u309A]?\u30FC |
      (?!\u304B\u3099\u309D\u3099)[\u3041-\u3096][\u3099\u309A]?\u309D |
      (?!\u30AB\u3099\u30FD\u3099)[\u30A1-\u30FA][\u3099\u309A]?\u30FD
    /x
    SMALL_KANA = "\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308E\u3095\u3096\u31F0-\u31FF"
    ORDINARY_KANA = "あいうえおつやゆよわかけくしすとぬはひふへほむらりるれろ"
    # Every kana that has a vowel, mapped to that vowel, which a following prolonged sound mark repeats.
    KANA_VOWELS = {
      "あ" => "あかさたなはまやらわ",
      "い" => "いきしちにひみりゐ",
      "う" => "うくすつぬふむゆる",
      "え" => "えけせてねへめれゑ",
      "お" => "おこそとのほもよろを"
    }.flat_map { |vowel, row| row.chars.map { |kana| [kana.freeze, vowel] } }.to_h.freeze #: Hash[String, String]
    private_constant :CANONICAL_DECOMPOSITIONS, :COMBINING_CLASSES, :DECIMAL_DIGITS, :DISTINCT_COMPATIBILITY_FORMS, :DISTINCT_COMPATIBILITY_CHARACTERS,
                     :COMPATIBILITY_DECOMPOSITIONS, :HANGUL_SYLLABLES, :COMBINING_MARKS, :IGNORED_CHARACTERS, :OTHER_DIGITS,
                     :KANA_REPETITIONS, :SMALL_KANA, :ORDINARY_KANA, :KANA_VOWELS

    # Returns the key under which Excel for Mac treats two names as the same name
    # ([ADR 0033](../../docs/adr/0033-names-compare-as-excel-compares-them.md)).
    #
    # Excel ignores letter case (including ß against SS), width, kana type and size, and most
    # compatibility differences (① against 1), and compares canonically equivalent sequences as
    # equal. It keeps accents, dakuten, the dotless i, and compatibility characters made of Han
    # (㈱ against (株)) distinct.
    #
    # @param name [String]
    # @return [String]
    # @api private
    #: (String name) -> String
    def self.excel_name_key(name)
      expanded = decompose_canonically(name.gsub(IGNORED_CHARACTERS, ""))
                 .gsub(/[^\x00-\x7F]/) { |char| COMPATIBILITY_DECOMPOSITIONS.fetch(char, char) }
      # Case folding would turn the iota subscript into the letter iota, which Excel keeps apart
      # from it, so the key holds a NUL, which no name can contain, in its place.
      folded = decompose_canonically(expanded.tr("\u0345", "\0").downcase(:fold))
               .gsub(COMBINING_MARKS) { |marks| order_combining_marks(marks) }
               .tr(OTHER_DIGITS, "001-91-91-91-9")
      fold_kana(folded)
    end

    # Replaces every character that has a canonical decomposition with it, without reordering marks.
    #: (String text) -> String
    def self.decompose_canonically(text)
      text.gsub(HANGUL_SYLLABLES) { |syllable| decompose_hangul(syllable.ord - 0xAC00) }
          .gsub(/[^\x00-\x7F]/) { |char| CANONICAL_DECOMPOSITIONS.fetch(char, char) }
    end
    private_class_method :decompose_canonically

    # Folds decomposed kana: expands repetition marks, then makes katakana hiragana and small
    # kana ordinary kana. A mark is expanded only directly after a kana, so in a run of marks
    # only the first one is.
    #
    # An iteration mark repeats the kana without its dakuten or handakuten. Excel treats ga
    # differently: its iteration mark repeats the dakuten, and a voiced one is not expanded.
    #: (String text) -> String
    def self.fold_kana(text)
      expanded = text.gsub(KANA_REPETITIONS) do |match|
        if match.end_with?("\u30FC")
          match.tr("\u30FC", KANA_VOWELS.fetch(ordinary_hiragana(match.chr), "\u30FC"))
        elsif match.match?(/\A[\u304B\u30AB]\u3099/)
          match.chop * 2
        else
          match.tr("\u309D\u30FD", match.chr)
        end
      end
      ordinary_hiragana(expanded)
    end
    private_class_method :fold_kana

    # Replaces katakana with hiragana and small kana with ordinary kana.
    #: (String text) -> String
    def self.ordinary_hiragana(text)
      text.tr("\u30A1-\u30F6\u30FD", "\u3041-\u3096\u309D").tr(SMALL_KANA, ORDINARY_KANA)
    end
    private_class_method :ordinary_hiragana

    # Returns the conjoining jamo of the Hangul syllable at the given offset from U+AC00.
    #: (Integer offset) -> String
    def self.decompose_hangul(offset)
      lead, rest = offset.divmod(588)
      vowel, trail = rest.divmod(28)
      jamo = [0x1100 + lead, 0x1161 + vowel]
      jamo << (0x11A7 + trail) unless trail.zero?
      jamo.pack("U*")
    end
    private_class_method :decompose_hangul

    # Sorts each run of non-starter marks by combining class, keeping equal classes in order
    # (the canonical ordering of Unicode normalization).
    #: (String marks) -> String
    def self.order_combining_marks(marks)
      classed = marks.chars.map { |mark| [COMBINING_CLASSES.fetch(mark, 0), mark] }
      runs = classed.slice_before { |combining_class, _mark| combining_class.zero? }
      # Array#join flattens the nested runs and groups.
      runs.map { |run| run.group_by(&:first).sort.map { |_combining_class, group| group.map(&:last) } }.join
    end
    private_class_method :order_combining_marks

    # Validates that table column names are non-empty and unique as Excel compares them.
    #
    # @param columns [Array<String, Hash, Elements::TableColumn>]
    # @return [void]
    # @raise [ArgumentError] If any column name is empty or duplicated (case-insensitive).
    # @api private
    #: (untyped columns) -> void
    def self.validate_table_columns!(columns)
      return unless columns.is_a?(Array)

      seen = Set.new #: Set[String]
      columns.each do |col|
        raw_name = if col.is_a?(Hash)
                     col[:name]
                   elsif col.respond_to?(:name)
                     col.name
                   else
                     col
                   end
        name = raw_name.to_s
        raise ArgumentError, "table column name must be a non-empty String" if name.empty?

        raise ArgumentError, "duplicate table column name: #{name.inspect}" unless seen.add?(excel_name_key(name))
      end
    end

    # Registers explicit table name and display_name, raising ArgumentError on case-insensitive duplicates.
    #
    # @param table [Hash] Normalized table options hash.
    # @param seen_names [Hash{String => Boolean}] Tracked lowercase table names.
    # @param seen_display_names [Hash{String => Boolean}] Tracked lowercase table display names.
    # @return [void]
    # @raise [ArgumentError] If name or display_name duplicates an existing entry.
    #: (Hash[Symbol, untyped] table, Hash[String, bool] seen_names, Hash[String, bool] seen_display_names) -> void
    def self.register_table_names!(table, seen_names, seen_display_names)
      name = table[:name]
      if name.is_a?(String)
        key = excel_name_key(name)
        raise ArgumentError, "Duplicate table name: #{name.inspect}" if seen_names.key?(key)

        seen_names[key] = true
      end

      display_name = table[:display_name]
      return unless display_name.is_a?(String)

      dkey = excel_name_key(display_name)
      raise ArgumentError, "Duplicate table display name: #{display_name.inspect}" if seen_display_names.key?(dkey)

      seen_display_names[dkey] = true
    end

    # Raises ArgumentError if a defined name with the same case-insensitive name and scope already exists.
    #
    # @param name [String]
    # @param local_sheet [String, nil] Local scope sheet name, or nil for workbook scope.
    # @param existing [Array<Hash>] Existing defined name entries.
    # @return [void]
    #: (String name, String? local_sheet, Array[untyped] existing) -> void
    def self.check_duplicate_defined_name!(name, local_sheet, existing)
      name_key = excel_name_key(name.to_s)
      scope_key = local_sheet && excel_name_key(local_sheet)
      duplicate = existing.any? do |entry|
        entry_name = entry.is_a?(Hash) ? entry[:name] : entry.name
        entry_scope = entry.is_a?(Hash) ? entry[:local_sheet_name] : entry.local_sheet_name
        excel_name_key(entry_name.to_s) == name_key && (entry_scope && excel_name_key(entry_scope)) == scope_key
      end
      raise ArgumentError, "Duplicate defined name #{name.inspect}#{" in scope #{local_sheet.inspect}" if local_sheet}" if duplicate
    end

    # Returns collision error messages where a table name or display_name matches any
    # workbook- or sheet-scoped defined name (case-insensitively).
    #
    # @param tables [Array<Hash, Elements::Table>]
    # @param defined_names [Array<Hash, Elements::DefinedName>]
    # @return [Array<String>]
    # @api private
    #: (Array[untyped] tables, Array[untyped] defined_names) -> Array[String]
    def self.table_defined_name_collisions(tables, defined_names)
      dn_by_key = {} #: Hash[String, String]
      defined_names.each do |dn|
        name = dn.is_a?(Hash) ? dn[:name] : dn.name
        dn_by_key[excel_name_key(name)] ||= name if name.is_a?(String)
      end

      collisions = [] #: Array[String]
      tables.each do |tbl|
        %i[name display_name].each do |attr|
          val = tbl.is_a?(Hash) ? tbl[attr] : tbl.public_send(attr)
          next unless val.is_a?(String) && !val.empty?

          match = dn_by_key[excel_name_key(val)]
          next unless match

          collisions << "table #{attr} #{val.inspect} collides with defined name #{match.inspect}"
        end
      end
      collisions
    end

    # Raises ArgumentError if any table name or display_name collides with any defined name (case-insensitive).
    #
    # @param tables [Array<Hash, Elements::Table>]
    # @param defined_names [Array<Hash, Elements::DefinedName>]
    # @return [void]
    # @raise [ArgumentError]
    # @api private
    #: (Array[untyped] tables, Array[untyped] defined_names) -> void
    def self.check_table_defined_name_collisions!(tables, defined_names)
      collisions = table_defined_name_collisions(tables, defined_names)
      raise ArgumentError, collisions.first unless collisions.empty?
    end

    # Normalizes merge cell range string into a canonical range reference (e.g. "A1:C3").
    #
    # @param range [String]
    # @param strict_excel_mode [Boolean]
    # @return [String]
    #: (String range, ?strict_excel_mode: bool) -> String
    def self.normalize_merge_range(range, strict_excel_mode: true)
      str = range.to_s
      bad = strict_excel_mode && (!str.match?(/\A[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?\z/) || parse_merge_bounds(str).nil?)
      raise ArgumentError, "Invalid merge range format: '#{str}'. Expected format like 'A1:B2'." if bad

      str
    end

    LEGACY_PASSWORD_HASH_PATTERN = /\A[0-9A-Fa-f]{4}\z/

    # Validates a legacy 16-bit XOR password hash string (4 hex digits per ECMA-376 / ADR 0031).
    #
    # @api private
    #: (Symbol key, untyped value) -> void
    def self.validate_legacy_password_hash!(key, value)
      return if value.is_a?(String) && value.match?(LEGACY_PASSWORD_HASH_PATTERN)

      raise ArgumentError, "#{key} must be a 4-character hexadecimal string"
    end

    # Normalizes protection options and unconditionally hashes a plain-text +password+ with SHA-512.
    # Legacy 16-bit XOR hashes must be passed explicitly via +legacy_password_hash+.
    #
    # @param opts [Hash]
    # @param element_class [Class, nil] Optional metadata record class for strict keyword validation.
    # @return [Hash]
    #: (Hash[untyped, untyped] opts, ?element_class: Class?) -> Hash[Symbol, untyped]
    def self.normalize_protection_options(opts, element_class: nil)
      normalized = opts.transform_keys(&:to_sym)
      plain_password = normalized.delete(:password)
      validate_legacy_password_hash!(:legacy_password_hash, normalized[:legacy_password_hash]) if normalized.key?(:legacy_password_hash) && !normalized[:legacy_password_hash].nil?
      unless plain_password.nil?
        raise ArgumentError, "password must be a non-empty String" unless plain_password.is_a?(String) && !plain_password.empty?

        msg = "cannot combine password with legacy_password_hash or pre-hashed SHA-512 fields"
        raise ArgumentError, msg if normalized[:legacy_password_hash] || normalized[:algorithm_name] || normalized[:hash_value] || normalized[:salt_value] || normalized[:spin_count]

        normalized.merge!(Ooxml::Utils.hash_password(plain_password))
      end
      normalized[:sheet] = true if element_class == Elements::SheetProtection && !normalized.key?(:sheet)
      element_class ? Elements::StrictKeywords.normalize(element_class, normalized) : normalized
    end

    # Normalizes workbook protection options. A plain-text +password+ is unconditionally hashed into
    # algorithm_name, hash_value, salt_value, and spin_count. Legacy 16-bit XOR hashes must be passed
    # explicitly via +legacy_password_hash+ / +legacy_revisions_password_hash+.
    #
    # @param opts [Hash]
    # @return [Hash]
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_workbook_protection(opts)
      normalized = opts.transform_keys(&:to_sym)
      password = normalized.delete(:password)
      %i[legacy_password_hash legacy_revisions_password_hash].each do |key|
        next unless normalized.key?(key) && !normalized[key].nil?

        validate_legacy_password_hash!(key, normalized[key])
      end
      unless password.nil?
        raise ArgumentError, "password must be a non-empty String" unless password.is_a?(String) && !password.empty?

        msg = "cannot combine password with legacy_password_hash or pre-hashed SHA-512 fields"
        raise ArgumentError, msg if normalized[:legacy_password_hash] || normalized[:algorithm_name] || normalized[:hash_value] || normalized[:salt_value] || normalized[:spin_count]

        normalized.merge!(Ooxml::Utils.hash_password(password))
      end
      Elements::StrictKeywords.normalize(Elements::WorkbookProtection, normalized)
    end

    # Normalizes column index or letter or Range to an array of 0-based column integers.
    #
    # @param index [Integer, String, Symbol, Range, Array]
    # @return [Array<Integer>]
    #: (untyped index) -> Array[Integer]
    def self.normalize_column_indices(index)
      case index
      when Range, Array
        index.map { |i| Elements::Cell._column_index(i) }
      else
        [Elements::Cell._column_index(index)]
      end
    end

    # Normalizes page margins into a compact hash.
    #
    # @param left [Float, nil]
    # @param right [Float, nil]
    # @param top [Float, nil]
    # @param bottom [Float, nil]
    # @param header [Float, nil]
    # @param footer [Float, nil]
    # @return [Hash{Symbol => Float}]
    #: (?left: Float?, ?right: Float?, ?top: Float?, ?bottom: Float?, ?header: Float?, ?footer: Float?) -> Hash[Symbol, Float]
    def self.normalize_page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      { left: left, right: right, top: top, bottom: bottom, header: header, footer: footer }.compact
    end

    # Normalizes table options hash.
    #
    # @param ref [String]
    # @param columns [Array<String>, Array<Hash>, Array<Symbol>]
    # @param name [String, nil]
    # @param display_name [String, nil]
    # @param style [String, Hash, nil]
    # @param opts [Hash]
    # @return [Hash]
    #: (String ref, columns: untyped, ?name: String?, ?display_name: String?, ?style: (String | Hash[Symbol, untyped])?, **untyped opts) -> Hash[Symbol, untyped]
    def self.normalize_table_options(ref, columns:, name: nil, display_name: nil, style: nil, **opts)
      validate_cell_range!(ref, context: "table")
      opts = validate_allowed_keywords(opts, allowed: TABLE_KEYS, context: "table") unless opts.empty?
      tbl = { ref: ref }
      cols = columns.is_a?(Array) ? columns : [columns]
      tbl[:columns] = cols.map do |c|
        if c.is_a?(Hash)
          col = validate_allowed_keywords(c, allowed: TABLE_COLUMN_KEYS, context: "table column")
          col[:name] = col[:name].to_s if col.key?(:name)
          calc_f = col[:calculated_column_formula] || col[:formula]
          col[:calculated_column_formula] = calc_f.to_s if calc_f
          tot_f = col[:totals_row_formula]
          col[:totals_row_formula] = tot_f.to_s if tot_f
          if col.key?(:totals_row_function)
            col[:totals_row_function] = Elements::Enums.normalize_input!(:totals_row_function, col[:totals_row_function], name: :totals_row_function)
          elsif tot_f
            col[:totals_row_function] = :custom
          end
          col
        else
          c.to_s
        end
      end
      tbl[:name] = name.to_s if name
      tbl[:display_name] = display_name.to_s if display_name
      tbl[:style] = style if style

      # Normalize total row options
      if opts.key?(:totals_row)
        Deprecation.warn("Table option totals_row: is deprecated and will be removed in 0.3.0; use totals_row_count: instead.", uplevel: nil)
        tr = opts.delete(:totals_row)
        tbl[:totals_row_count] = if tr == true
                                   1
                                 elsif tr == false
                                   0
                                 else
                                   tr.to_i
                                 end
      elsif opts.key?(:totals_row_count)
        tbl[:totals_row_count] = opts.delete(:totals_row_count).to_i
      end

      tbl.merge!(opts)
      tbl
    end

    # Converts a cell range (e.g. "A1:B2" or "A1") to an absolute reference format (e.g. "$A$1:$B$2" or "$A$1").
    #
    # @param range [String]
    # @return [String]
    #: (String range) -> String
    def self.absolute_range(range)
      range.gsub(/(?:\$)?([A-Z]+)(?:\$)?(\d+)\b/, '$\1$\2')
    end

    # Normalizes row values: if given a column-keyed Hash, converts to a sparse Array.
    # If already an Array or other non-Hash enumerable, returns as-is without allocations.
    #
    # @param values [Array<Object>, Hash{String, Integer, Symbol => Object}, nil]
    # @return [Array<Object>, nil]
    #: (untyped values) -> untyped
    def self.normalize_row_values(values)
      return values unless values.is_a?(Hash)

      cells_array = []
      values.each do |k, v|
        cells_array[Elements::Cell._column_index(k)] = v
      end
      cells_array
    end

    # Normalizes row styles: if given a Hash of column-keyed styles (including Ranges/Arrays),
    # expands to a sparse Array of styles. If already an Array or nil, returns as-is without allocations.
    #
    # @param styles [untyped]
    # @return [untyped]
    # @raise [ArgumentError] If the Hash looks like an inline style rather than columns mapped to styles.
    #: (untyped styles) -> untyped
    def self.normalize_row_styles(styles)
      return styles unless styles.is_a?(Hash)

      styles_array = []
      styles.each do |k, v|
        check_column_style!(k, v)
        if k.is_a?(Range) || k.is_a?(Array)
          k.each { |idx| styles_array[Elements::Cell._column_index(idx)] = v }
        else
          styles_array[Elements::Cell._column_index(k)] = v
        end
      end
      styles_array
    end

    # Hint for a cell_styles Hash that reads like an inline style.
    INLINE_CELL_STYLES_HINT = "a Hash given to cell_styles maps columns to styles; " \
                              "pass inline styles in an Array, as in cell_styles: [{ bold: true }], " \
                              "or style the whole row with row_style: { bold: true }"

    # Raises when an entry of a cell_styles Hash cannot be a column mapped to a style:
    # a style option name as the key (a column name has at most three letters), or a
    # value that is not a style name, a style index, an inline style, or nil.
    #
    # @param column [Object] The entry's key.
    # @param style [Object] The entry's value.
    # @return [void]
    # @raise [ArgumentError]
    #: (untyped column, untyped style) -> void
    def self.check_column_style!(column, style)
      raise ArgumentError, "#{column.inspect} is a style option, but #{INLINE_CELL_STYLES_HINT}" if StyleBuilder::OPTION_KEYS.include?(column)

      case style
      when nil, String, Symbol, Integer, Hash
        nil
      else
        raise ArgumentError, "#{style.inspect} for column #{column.inspect} is not a style; #{INLINE_CELL_STYLES_HINT}"
      end
    end

    # Style names that select the workbook's default cell format.
    DEFAULT_STYLE_NAMES = [:default, :none, "default", "none"].freeze

    # Returns the candidate closest to +word+ (by DidYouMean), or nil.
    #
    # @param word [String, Symbol]
    # @param candidates [Array<String, Symbol>]
    # @return [String, nil]
    #: (String | Symbol word, Array[String | Symbol] candidates) -> String?
    def self.closest_name(word, candidates)
      return nil unless defined?(DidYouMean::SpellChecker)

      DidYouMean::SpellChecker.new(dictionary: candidates.map(&:to_s)).correct(word.to_s).first
    end

    # Raises ArgumentError when +name+ is a style name that has not been defined.
    # Integers (style indexes), Hashes (inline styles), nil, and DEFAULT_STYLE_NAMES pass.
    #
    # @param name [Object] Style reference given by the caller.
    # @param defined_names [Array<String>, Hash{String => Object}] Defined style names.
    # @return [void]
    # @raise [ArgumentError] if +name+ is an undefined style name.
    #: (untyped name, untyped defined_names) -> void
    def self.check_style_name!(name, defined_names)
      return unless name.is_a?(String) || name.is_a?(Symbol)
      return if DEFAULT_STYLE_NAMES.include?(name) || defined_names.include?(name.to_s)

      user_names = defined_names.to_a.map { |n| n.is_a?(Array) ? n.first : n }.map(&:to_s).reject { |n| n.start_with?("__") }.sort
      message = "Undefined style #{name.inspect}"
      suggestion = closest_name(name, user_names)
      message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
      message << (user_names.empty? ? " (no styles are defined; define one with style(name, ...))" : " (defined styles: #{user_names.map { |n| n.to_sym.inspect }.join(", ")})")
      raise ArgumentError, message
    end

    # Number formats given to Date and Time cell values that have no format of their own.
    DATE_NUMBER_FORMAT = "yyyy-mm-dd"
    TIME_NUMBER_FORMAT = "yyyy-mm-dd hh:mm:ss"

    # Decides whether a Date or Time value styled with +style_builder+ needs a variant of
    # that style carrying the default date or time number format. Without it, a style such
    # as bold: true replaces the date format and Excel shows the bare serial number.
    #
    # @param value [Object] Cell value.
    # @param style_name [String] Name of the cell's style.
    # @param style_builder [StyleBuilder, nil] The style's definition.
    # @return [Array(String, String), nil] Variant style name and number format, or nil.
    #: (untyped value, String style_name, StyleBuilder? style_builder) -> [String, String]?
    def self.date_style_variant(value, style_name, style_builder)
      return nil if style_builder.nil? || style_builder.number_format

      case value
      when Time, DateTime then ["#{style_name}__xlsxrb_time", TIME_NUMBER_FORMAT]
      when Date then ["#{style_name}__xlsxrb_date", DATE_NUMBER_FORMAT]
      end
    end

    # Validates row index and height against Excel limits in strict mode.
    #
    # @param row_index [Integer]
    # @param height [Float, Integer, nil]
    # @param strict_excel_mode [Boolean]
    # @return [void]
    #: (Integer row_index, Float | Integer | nil height, ?strict_excel_mode: bool) -> void
    def self.validate_row_bounds!(row_index, height, strict_excel_mode: true)
      return unless strict_excel_mode

      raise ArgumentError, "Row index #{row_index} exceeds Excel limit of 1,048,576 rows" if row_index >= 1_048_576
      raise ArgumentError, "Row height #{height} must be between 0 and 409 points (Excel limitation)" if height && (height.negative? || height > 409)
    end

    # Compresses a sorted or unsorted collection of integers and/or ranges into minimal disjoint [start, finish] runs.
    # Operates on intervals directly without expanding ranges into individual integer arrays.
    #
    # @param values [Integer, Range, Enumerable, nil]
    # @return [Array<Array(Integer, Integer)>]
    #: (untyped values) -> Array[[Integer, Integer]]
    def self.compress_runs(values)
      intervals = []
      items = values.is_a?(Array) ? values : [values]
      items.each do |item|
        case item
        when Range
          first = item.begin
          last = item.exclude_end? ? item.end - 1 : item.end
          intervals << [first, last] if first <= last
        when Integer
          intervals << [item, item]
        end
      end

      merged = []
      intervals.sort.each do |s, e|
        last = merged.last
        if !last || s > last.last + 1
          merged << [s, e]
        else
          last[1] = [last.last, e].max
        end
      end
      merged
    end

    # Returns minimal disjoint runs within min..max that are NOT present in excluded.
    #
    # @param excluded [Integer, Range, Enumerable, nil]
    # @param min [Integer]
    # @param max [Integer]
    # @return [Array<Array(Integer, Integer)>]
    #: (untyped excluded, Integer min, Integer max) -> Array[[Integer, Integer]]
    def self.complement_runs(excluded, min, max)
      runs = []
      start_pt = min
      compress_runs(excluded).each do |e_start, e_end|
        if e_end >= start_pt && e_start <= max
          runs << [start_pt, e_start - 1] if e_start > start_pt
          start_pt = e_end + 1
        end
      end
      runs << [start_pt, max] if start_pt <= max
      runs
    end

    # Builds an A1-style reference from a column interval [col_start, col_end] (0-based)
    # and a row interval [row_start, row_end] (0-based row index).
    #
    # @param col_run [Array(Integer, Integer)]
    # @param row_run [Array(Integer, Integer)]
    # @return [String]
    #: (Array[Integer] col_run, Array[Integer] row_run) -> String
    def self.area_ref(col_run, row_run)
      c1, c2 = col_run
      r1, r2 = row_run
      ref1 = "#{Elements::Cell._column_letter(c1)}#{r1 + 1}"
      c1 == c2 && r1 == r2 ? ref1 : "#{ref1}:#{Elements::Cell._column_letter(c2)}#{r2 + 1}"
    end

    # Combines column intervals and row intervals into chunked space-delimited sqref strings
    # respecting the maximum reference limit per dataValidation tag (default 32,767).
    #
    # @param col_runs [Array<Array(Integer, Integer)>]
    # @param row_runs [Array<Array(Integer, Integer)>]
    # @param max_per_validation [Integer]
    # @return [Array<String>]
    # @raise [ArgumentError] if a run falls outside the Excel grid.
    #: (Array[Array[Integer]] col_runs, Array[Array[Integer]] row_runs, ?Integer max_per_validation) -> Array[String]
    def self.chunked_sqrefs(col_runs, row_runs, max_per_validation = MAX_REFS_PER_VALIDATION)
      validate_runs!(row_runs, MAX_ROW, "Row", "rows")
      validate_runs!(col_runs, MAX_COLUMN, "Column", "columns")
      refs = col_runs.flat_map { |col_run| row_runs.map { |row_run| area_ref(col_run, row_run) } }
      refs.each_slice(max_per_validation).map { |chunk| chunk.join(" ") }
    end

    # Raises if any [start, finish] run lies outside 0...limit.
    #
    # @param runs [Array<Array(Integer, Integer)>]
    # @param limit [Integer] Number of valid indices (e.g. MAX_ROW).
    # @param label [String] Capitalized axis name for the error message.
    # @param plural [String] Plural axis name for the error message.
    # @return [void]
    #: (Array[Array[Integer]] runs, Integer limit, String label, String plural) -> void
    def self.validate_runs!(runs, limit, label, plural)
      runs.each do |first, last|
        bad = first.negative? ? first : last
        next if bad.between?(0, limit - 1)

        raise ArgumentError, "#{label} index #{bad} is out of range: #{plural} are 0-based and must be between 0 and #{limit - 1}"
      end
    end

    # Quotes a sheet name for use in formula and defined name references, escaping single quotes with double single quotes.
    #
    # @param sheet_name [String, Object]
    # @return [String]
    #: (untyped sheet_name) -> String
    def self.quote_sheet_name(sheet_name)
      "'#{sheet_name.to_s.gsub("'", "''")}'"
    end

    # Converts a cell reference, rectangular cell range, column range, or row range to absolute $ form.
    # Returns nil if the input is not a coordinate or range.
    #
    # @param ref [String]
    # @return [String, nil]
    #: (String ref) -> String?
    def self.format_absolute_reference(ref)
      u = ref.upcase
      case u
      when /\A\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?\z/
        absolute_range(u)
      when /\A\$?([A-Z]{1,3}):\$?([A-Z]{1,3})\z/, /\A\$?(\d+):\$?(\d+)\z/
        "$#{Regexp.last_match(1)}:$#{Regexp.last_match(2)}"
      end
    end

    # Normalizes defined name value, auto-formatting bare coordinates and ranges with sheet quotes and absolute dollar references.
    # Leaves constants, formulas, and already-qualified references untouched.
    #
    # @param value [Object, nil]
    # @param sheet [String, nil]
    # Validates and resolves a +defined_name+ +scope:+ option to a local sheet name or nil.
    #
    # @param scope [Symbol, String, nil] Scope identifier (:workbook, :sheet, or a sheet name String).
    # @param current_sheet [String, nil] Current worksheet name when called on a worksheet builder.
    # @return [String, nil]
    # @raise [ArgumentError] If +scope+ is invalid or +:sheet+ is used outside a worksheet.
    # @api private
    #: (untyped scope, ?current_sheet: String?) -> String?
    def self.resolve_defined_name_scope(scope, current_sheet: nil)
      case scope
      when nil, :workbook
        nil
      when :sheet
        raise ArgumentError, "scope: :sheet is only valid on a worksheet; pass a sheet name String or :workbook" unless current_sheet

        current_sheet
      when String
        raise ArgumentError, "Invalid defined_name scope: #{scope.inspect} (expected :workbook, :sheet, or a sheet name String)" if scope.empty?

        scope
      else
        raise ArgumentError, "Invalid defined_name scope: #{scope.inspect} (expected :workbook, :sheet, or a sheet name String)"
      end
    end

    # @param col [Integer, String, nil]
    # @param rows [Integer, Range, nil]
    # @param range [String, nil]
    # @return [String]
    #: (?untyped value, ?sheet: untyped, ?columns: untyped, ?rows: untyped, ?range: untyped) -> String
    def self.normalize_defined_name_value(value = nil, sheet: nil, columns: nil, rows: nil, range: nil)
      if range
        value = range
      elsif columns || rows
        if columns.instance_of?(Range)
          c1 = Elements::Cell._column_letter(Elements::Cell._column_index(columns.begin))
          c2_raw = columns.end
          c2_idx = if c2_raw.instance_of?(Integer)
                     columns.exclude_end? ? c2_raw - 1 : c2_raw
                   else
                     Elements::Cell._column_index(c2_raw)
                   end
          c2 = Elements::Cell._column_letter(c2_idx)
          value = if rows.instance_of?(Range)
                    r1 = rows.begin
                    r2 = rows.exclude_end? ? rows.end - 1 : rows.end
                    "$#{c1}$#{r1 + 1}:$#{c2}$#{r2 + 1}"
                  elsif rows
                    "$#{c1}$#{rows + 1}:$#{c2}$#{rows + 1}"
                  else
                    "$#{c1}:$#{c2}"
                  end
        else
          c_letter = Elements::Cell._column_letter(columns ? Elements::Cell._column_index(columns) : 0)
          value = if rows.is_a?(Range)
                    r1 = rows.begin
                    r2 = rows.exclude_end? ? rows.end - 1 : rows.end
                    "$#{c_letter}$#{r1 + 1}:$#{c_letter}$#{r2 + 1}"
                  elsif rows
                    "$#{c_letter}$#{rows + 1}"
                  else
                    "$#{c_letter}:$#{c_letter}"
                  end
        end
      end

      str = value.to_s
      abs = format_absolute_reference(str)
      if abs
        sheet ? "#{quote_sheet_name(sheet)}!#{abs}" : abs
      else
        str
      end
    end

    # Normalizes print titles repeating row specification to an Excel range string (e.g. "1:2").
    # Accepts 0-based Integer, 0-based Range, or 1-based Excel range string.
    #
    # @param rows [Integer, Range, String, nil]
    # @return [String, nil]
    #: (untyped rows) -> String?
    def self.normalize_print_titles_rows(rows)
      return nil if rows.nil?

      case rows
      when Integer
        "#{rows + 1}:#{rows + 1}"
      when Range
        r1 = rows.begin
        r2 = rows.exclude_end? ? rows.end - 1 : rows.end
        "#{r1 + 1}:#{r2 + 1}"
      else
        rows.to_s
      end
    end

    # Normalizes print titles repeating column specification to an Excel range string (e.g. "A:B").
    # Accepts 0-based Integer, Symbol, Range, or Excel column range string.
    #
    # @param columns [Integer, Symbol, Range, String, nil]
    # @return [String, nil]
    #: (untyped columns) -> String?
    def self.normalize_print_titles_columns(columns)
      return nil if columns.nil?

      case columns
      when Integer, Symbol
        letter = Elements::Cell._column_letter(Elements::Cell._column_index(columns))
        "#{letter}:#{letter}"
      when Range
        c1 = Elements::Cell._column_letter(Elements::Cell._column_index(columns.begin))
        c2_val = columns.exclude_end? ? Elements::Cell._column_index(columns.end) - 1 : Elements::Cell._column_index(columns.end)
        c2 = Elements::Cell._column_letter(c2_val)
        "#{c1}:#{c2}"
      else
        s = columns.to_s
        s.include?(":") ? s : "#{s}:#{s}"
      end
    end

    # Normalizes data validation arguments (sqref, coordinate targeting, list arrays, input/error message inference).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [DataValidationBuilder]
    # @return [Array<Hash>]
    #: (?String? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_data_validation(sqref = nil, **opts)
      if block_given?
        builder = Xlsxrb::DataValidationBuilder.new(sqref, **opts)
        yield builder
        opts = builder.to_h
      else
        opts = opts.dup
      end
      sqref = opts.delete(:sqref) || sqref
      normalize_deprecated_dv_options!(opts)

      list_val = opts.delete(:list)
      if list_val.is_a?(Array)
        opts[:type] ||= :list
        opts[:formula1] ||= %("#{list_val.join(",")}")
      end

      # ST_Xstring conversion for newlines in prompt and error messages
      opts[:prompt] = opts[:prompt].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:prompt]
      opts[:error] = opts[:error].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:error]
      opts[:prompt_title] = opts[:prompt_title].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:prompt_title]
      opts[:error_title] = opts[:error_title].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:error_title]

      # Auto-infer show_input_message / show_error_message
      opts[:show_input_message] = true if !opts.key?(:show_input_message) && (!opts[:prompt].nil? || !opts[:prompt_title].nil?)
      opts[:show_error_message] = true if !opts.key?(:show_error_message) && (!opts[:error].nil? || !opts[:error_title].nil?)

      # Determine sqrefs
      sqrefs = []
      has_coords = opts.key?(:columns) || opts.key?(:rows)
      if sqref.nil? && has_coords
        cols_val = opts.delete(:columns)
        raw_cols = cols_val || 0

        rows_val = opts.delete(:rows)
        raw_rows = rows_val || (0...Xlsxrb::MAX_ROW)

        except_rows = opts.delete(:except_rows)

        col_indices = normalize_column_indices(raw_cols)
        col_runs = compress_runs(col_indices)
        row_runs = compress_runs(raw_rows)
        row_runs = row_runs.flat_map { |s, e| complement_runs(except_rows, s, e) } if except_rows
        sqrefs = chunked_sqrefs(col_runs, row_runs)
      elsif sqref
        opts.delete(:columns)
        opts.delete(:rows)
        opts.delete(:except_rows)
        str_sqref = validate_sqref!(sqref, context: "data validation")
        refs = str_sqref.split
        sqrefs = if refs.size > Xlsxrb::MAX_REFS_PER_VALIDATION
                   refs.each_slice(Xlsxrb::MAX_REFS_PER_VALIDATION).map { |chunk| chunk.join(" ") }
                 else
                   [str_sqref]
                 end
      end

      raise ArgumentError, "data validation sqref or coordinates (columns/rows) must be provided" if sqrefs.empty?

      validate_enum_fields!(opts, DATA_VALIDATION_ENUMS)
      opts = validate_strict_keywords(Xlsxrb::Elements::DataValidation, opts)
      sqrefs.map { |ref| opts.merge(sqref: ref) }
    end

    # Normalizes deprecated data validation option aliases with deprecation warnings.
    #: (Hash[untyped, untyped] opts) -> void
    def self.normalize_deprecated_dv_options!(opts)
      {
        show_drop_down: :hide_drop_down,
        error_message: :error,
        prompt_message: :prompt
      }.each do |old_key, new_key|
        next unless opts.key?(old_key)

        legacy = opts.delete(old_key)
        next if opts.key?(new_key)

        Deprecation.warn(
          "data_validation option :#{old_key} is deprecated and will be removed in 0.3.0; use :#{new_key} instead."
        )
        opts[new_key] = legacy
      end
    end
    private_class_method :normalize_deprecated_dv_options!

    DATA_VALIDATION_ENUMS = {
      type: :data_validation_type,
      operator: :data_validation_operator,
      error_style: :data_validation_error_style,
      ime_mode: :data_validation_ime_mode
    }.freeze
    CONDITIONAL_FORMAT_ENUMS = {
      type: :cf_type,
      operator: :cf_operator,
      time_period: :cf_time_period
    }.freeze
    FONT_FILL_STYLE_ENUMS = {
      vert_align: :vertical_align_run,
      vertical_align: :vertical_align_run,
      scheme: :font_scheme,
      pattern: :pattern_type,
      pattern_type: :pattern_type
    }.freeze
    PAGE_SETUP_ENUMS = {
      orientation: :orientation,
      page_order: :page_order,
      cell_comments: :cell_comments
    }.freeze
    SHEET_VIEW_ENUMS = {
      view: :sheet_view_type
    }.freeze
    PANE_ENUMS = {
      active_pane: :pane,
      state: :pane_state
    }.freeze
    SPARKLINE_GROUP_ENUMS = {
      type: :sparkline_type,
      display_empty_cells_as: :display_empty_cells_as
    }.freeze
    CHART_ENUMS = {
      type: :chart_type,
      grouping: :chart_grouping,
      edit_as: :edit_as,
      bar_dir: :chart_bar_direction,
      disp_blanks_as: :chart_display_blanks_as,
      display_blanks_as: :chart_display_blanks_as,
      scatter_style: :chart_scatter_style,
      radar_style: :chart_radar_style,
      bar_shape: :chart_bar_shape,
      size_represents: :chart_size_represents,
      of_pie_type: :chart_of_pie_type,
      split_type: :chart_split_type,
      cat_axis_orientation: :chart_axis_orientation,
      val_axis_orientation: :chart_axis_orientation,
      sec_val_axis_orientation: :chart_axis_orientation,
      ser_axis_orientation: :chart_axis_orientation,
      cat_axis_pos: :chart_axis_position,
      val_axis_pos: :chart_axis_position,
      sec_val_axis_pos: :chart_axis_position,
      ser_axis_pos: :chart_axis_position,
      cat_axis_tick_lbl_pos: :chart_tick_label_position,
      val_axis_tick_lbl_pos: :chart_tick_label_position,
      sec_val_axis_tick_lbl_pos: :chart_tick_label_position,
      ser_axis_tick_lbl_pos: :chart_tick_label_position,
      cat_axis_major_tick_mark: :chart_tick_mark,
      cat_axis_minor_tick_mark: :chart_tick_mark,
      val_axis_major_tick_mark: :chart_tick_mark,
      val_axis_minor_tick_mark: :chart_tick_mark,
      sec_val_axis_major_tick_mark: :chart_tick_mark,
      sec_val_axis_minor_tick_mark: :chart_tick_mark,
      ser_axis_major_tick_mark: :chart_tick_mark,
      ser_axis_minor_tick_mark: :chart_tick_mark,
      cat_axis_crosses: :chart_axis_crosses,
      val_axis_crosses: :chart_axis_crosses,
      sec_val_axis_crosses: :chart_axis_crosses,
      cat_axis_lbl_algn: :chart_label_alignment,
      val_axis_cross_between: :chart_axis_cross_between,
      sec_val_axis_cross_between: :chart_axis_cross_between,
      cat_axis_base_time_unit: :chart_time_unit,
      cat_axis_major_time_unit: :chart_time_unit,
      cat_axis_minor_time_unit: :chart_time_unit
    }.freeze
    CHART_AXIS_ENUMS = {
      orientation: :chart_axis_orientation,
      position: :chart_axis_position,
      tick_lbl_pos: :chart_tick_label_position,
      major_tick_mark: :chart_tick_mark,
      minor_tick_mark: :chart_tick_mark,
      crosses: :chart_axis_crosses,
      cross_between: :chart_axis_cross_between,
      lbl_algn: :chart_label_alignment,
      base_time_unit: :chart_time_unit,
      major_time_unit: :chart_time_unit,
      minor_time_unit: :chart_time_unit
    }.freeze
    CHART_LAYOUT_ENUMS = {
      target: :chart_layout_target,
      x_mode: :chart_layout_mode,
      y_mode: :chart_layout_mode,
      w_mode: :chart_layout_mode,
      h_mode: :chart_layout_mode
    }.freeze
    CHART_SERIES_ENUMS = {
      type: :chart_type,
      chart_type: :chart_type,
      shape: :chart_bar_shape,
      marker_symbol: :chart_marker_style
    }.freeze
    CHART_ERROR_BAR_ENUMS = {
      direction: :chart_error_direction,
      bar_type: :chart_error_bar_type,
      val_type: :chart_error_value_type
    }.freeze
    private_constant :DATA_VALIDATION_ENUMS, :CONDITIONAL_FORMAT_ENUMS, :FONT_FILL_STYLE_ENUMS,
                     :CHART_AXIS_ENUMS, :CHART_LAYOUT_ENUMS, :CHART_SERIES_ENUMS, :CHART_ERROR_BAR_ENUMS

    # Validates nested chart layout enums in-place/shallowly.
    #
    # @api private
    #: (untyped layout) -> untyped
    def self.validate_chart_layout!(layout)
      validate_enum_fields!(layout, CHART_LAYOUT_ENUMS) if layout.is_a?(Hash)
      layout
    end

    # Validates and normalizes a DrawingML color specification to a 6-digit uppercase RGB hex string
    # or preserves a scheme color hash (`{ scheme: ..., transforms: ... }`).
    #
    # @param color [String, Symbol, Elements::Color, Hash, nil] Color value.
    # @param context [String] Caller label for error messages.
    # @return [String, Hash, nil]
    # @raise [ArgumentError] If +color+ is not a valid RGB hex string, named color Symbol, Elements::Color with rgb, or scheme Hash.
    # @api private
    #: (untyped color, ?context: String) -> untyped
    def self.normalize_drawing_color!(color, context: "drawing")
      case color
      when nil
        nil
      when Symbol
        argb = StyleBuilder.named_color_rgb(color)
        raise ArgumentError, "Invalid #{context} color: #{color.inspect}" unless argb

        argb[-6, 6].upcase
      when String
        if color.match?(/\A#[0-9A-Fa-f]{3}\z/)
          color[1, 3].chars.map { |ch| ch * 2 }.join.upcase
        else
          hex = color.delete_prefix("#")
          case hex
          when /\A[0-9A-Fa-f]{6}\z/
            hex.upcase
          when /\A[0-9A-Fa-f]{8}\z/
            raise ArgumentError, "Invalid #{context} color: #{color.inspect} (non-FF alpha is not supported in srgbClr; use fill_alpha:/line_alpha: instead)" unless hex[0, 2].casecmp?("FF")

            hex[2, 6].upcase
          else
            raise ArgumentError, "Invalid #{context} color: #{color.inspect} (expected #RGB, 6-digit RGB, or FF-prefixed 8-digit ARGB hex String or named color Symbol)"
          end
        end
      when Elements::Color
        raise ArgumentError, "Invalid #{context} color: #{color.inspect} (DrawingML srgbClr requires rgb)" unless color.rgb

        rgb = color.rgb
        raise ArgumentError, "Invalid #{context} color: #{color.inspect} (non-FF alpha is not supported in srgbClr; use fill_alpha:/line_alpha: instead)" if rgb.length == 8 && !rgb[0, 2].casecmp?("FF")

        rgb[-6, 6].upcase
      when Hash
        return color if color.key?(:scheme)
        return normalize_drawing_color!(color[:rgb], context: context) if color.key?(:rgb)

        raise ArgumentError, "Invalid #{context} color: #{color.inspect}"
      else
        raise ArgumentError, "Invalid #{context} color: #{color.inspect}"
      end
    end

    # Normalizes color fields inside a shape options hash in-place.
    #
    # @param opts [Hash]
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_shape_colors!(opts)
      %i[fill_color line_color].each do |key|
        opts[key] = normalize_drawing_color!(opts[key], context: "shape #{key}") if opts.key?(key)
      end
      if opts[:gradient_fill].is_a?(Hash) && opts[:gradient_fill][:stops].is_a?(Array)
        opts[:gradient_fill] = opts[:gradient_fill].merge(
          stops: opts[:gradient_fill][:stops].map { |gs| gs.is_a?(Hash) && gs.key?(:color) ? gs.merge(color: normalize_drawing_color!(gs[:color], context: "shape gradient_fill stop color")) : gs }
        )
      end
      if opts[:pattern_fill].is_a?(Hash)
        pf = opts[:pattern_fill].dup
        %i[fg_color bg_color].each { |key| pf[key] = normalize_drawing_color!(pf[key], context: "shape pattern_fill #{key}") if pf.key?(key) }
        opts[:pattern_fill] = pf
      end
      if opts[:text_font].is_a?(Hash)
        tf = opts[:text_font].dup
        %i[color line_color highlight].each { |key| tf[key] = normalize_drawing_color!(tf[key], context: "shape text_font #{key}") if tf.key?(key) }
        opts[:text_font] = tf
      end
      %i[outer_shadow inner_shadow glow].each do |key|
        next unless opts[key].is_a?(Hash) && opts[key].key?(:color)

        opts[key] = opts[key].merge(color: normalize_drawing_color!(opts[key][:color], context: "shape #{key} color"))
      end
      opts
    end

    # Normalizes color fields inside a chart sub-hash (axis, title, legend, plot_area, chart_space, wall) in-place.
    #
    # @api private
    #: (untyped obj, String context) -> untyped
    def self.normalize_drawing_box_colors!(obj, context)
      return obj unless obj.is_a?(Hash)

      out = obj.dup
      %i[fill_color line_color].each do |key|
        out[key] = normalize_drawing_color!(out[key], context: "#{context} #{key}") if out.key?(key)
      end
      out[:font] = out[:font].merge(color: normalize_drawing_color!(out[:font][:color], context: "#{context} font color")) if out[:font].is_a?(Hash) && out[:font].key?(:color)
      out
    end

    # Normalizes color fields inside a chart series hash.
    #
    # @api private
    #: (untyped series) -> untyped
    def self.normalize_chart_series_colors!(series)
      return series unless series.is_a?(Hash)

      out = series.dup
      %i[fill_color line_color marker_fill marker_line_color].each do |key|
        out[key] = normalize_drawing_color!(out[key], context: "chart series #{key}") if out.key?(key)
      end
      if out[:data_points].is_a?(Array)
        out[:data_points] = out[:data_points].map do |dp|
          dp.is_a?(Hash) && dp.key?(:fill_color) ? dp.merge(fill_color: normalize_drawing_color!(dp[:fill_color], context: "chart data_point fill_color")) : dp
        end
      end
      out
    end

    # Validates nested chart legend enums.
    #
    # @api private
    #: (untyped legend) -> untyped
    def self.validate_chart_legend!(legend)
      return legend unless legend.is_a?(Hash)

      validate_enum_fields!(legend, { position: :chart_legend_position })
      validate_chart_layout!(legend[:layout]) if legend.key?(:layout)
      legend
    end

    # Validates nested chart data label enums.
    #
    # @api private
    #: (untyped data_labels) -> untyped
    def self.validate_chart_data_labels!(data_labels)
      return data_labels unless data_labels.is_a?(Hash)

      validate_enum_fields!(data_labels, { position: :chart_data_label_position })
      if data_labels[:labels].is_a?(Array)
        data_labels[:labels].each do |lbl|
          next unless lbl.is_a?(Hash)

          validate_enum_fields!(lbl, { position: :chart_data_label_position })
          validate_chart_layout!(lbl[:layout]) if lbl.key?(:layout)
        end
      end
      data_labels
    end

    # Validates nested chart display units enum.
    #
    # @api private
    #: (untyped disp_units) -> untyped
    def self.validate_chart_disp_units!(disp_units)
      if disp_units.is_a?(Hash)
        validate_enum_fields!(disp_units, { built_in_unit: :chart_built_in_unit })
      elsif !disp_units.nil?
        Elements::Enums.normalize_input!(:chart_built_in_unit, disp_units, name: :disp_units)
      end
      disp_units
    end

    # Validates nested chart axis enums.
    #
    # @api private
    #: (untyped axis) -> untyped
    def self.validate_chart_axis!(axis)
      return axis unless axis.is_a?(Hash)

      raise ArgumentError, "unknown keyword: :pos for chart axis; use :position" if axis.key?(:pos)

      validate_enum_fields!(axis, CHART_AXIS_ENUMS)
      validate_chart_disp_units!(axis[:disp_units]) if axis.key?(:disp_units)
      axis
    end

    # Validates nested chart trendline enums.
    #
    # @api private
    #: (untyped trendline) -> untyped
    def self.validate_chart_trendline!(trendline)
      return trendline unless trendline.is_a?(Hash)

      validate_enum_fields!(trendline, { type: :chart_trendline_type })
      validate_chart_layout!(trendline[:label][:layout]) if trendline[:label].is_a?(Hash) && trendline[:label].key?(:layout)
      trendline
    end

    # Validates nested chart error bars enums.
    #
    # @api private
    #: (untyped error_bars) -> untyped
    def self.validate_chart_error_bars!(error_bars)
      validate_enum_fields!(error_bars, CHART_ERROR_BAR_ENUMS) if error_bars.is_a?(Hash)
      error_bars
    end

    # Validates nested chart marker enums.
    #
    # @api private
    #: (untyped marker) -> untyped
    def self.validate_chart_marker!(marker)
      validate_enum_fields!(marker, { symbol: :chart_marker_style }) if marker.is_a?(Hash)
      marker
    end

    # Validates nested chart series enums.
    #
    # @api private
    #: (untyped series) -> untyped
    def self.validate_chart_series!(series)
      return series unless series.is_a?(Hash)

      raise ArgumentError, "unknown keyword: :cat_ref for chart series; use :categories" if series.key?(:cat_ref)
      raise ArgumentError, "unknown keyword: :val_ref for chart series; use :values" if series.key?(:val_ref)

      validate_enum_fields!(series, CHART_SERIES_ENUMS)
      validate_chart_marker!(series[:marker]) if series.key?(:marker)
      validate_chart_data_labels!(series[:data_labels]) if series.key?(:data_labels)
      if series[:data_points].is_a?(Array)
        series[:data_points].each do |dp|
          validate_enum_fields!(dp, { marker_symbol: :chart_marker_style }) if dp.is_a?(Hash)
        end
      end
      validate_chart_trendline!(series[:trendline]) if series.key?(:trendline)
      series[:trendlines].each { |tl| validate_chart_trendline!(tl) } if series[:trendlines].is_a?(Array)
      validate_chart_error_bars!(series[:error_bars]) if series.key?(:error_bars)
      series[:error_bars_list].each { |eb| validate_chart_error_bars!(eb) } if series[:error_bars_list].is_a?(Array)
      series
    end

    # Validates all flat and nested chart enum options.
    #
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.validate_chart_options!(opts)
      validate_enum_fields!(opts, CHART_ENUMS)
      %i[title_fill_color title_line_color cat_axis_fill cat_axis_line_color val_axis_fill val_axis_line_color cat_axis_title_fill cat_axis_title_line_color val_axis_title_fill val_axis_title_line_color].each do |key|
        opts[key] = normalize_drawing_color!(opts[key], context: "chart #{key}") if opts.key?(key)
      end
      opts[:title_font] = opts[:title_font].merge(color: normalize_drawing_color!(opts[:title_font][:color], context: "chart title_font color")) if opts[:title_font].is_a?(Hash) && opts[:title_font].key?(:color)
      opts[:title] = normalize_drawing_box_colors!(opts[:title], "chart title") if opts[:title].is_a?(Hash)
      if opts.key?(:legend)
        validate_chart_legend!(opts[:legend])
        opts[:legend] = normalize_drawing_box_colors!(opts[:legend], "chart legend") if opts[:legend].is_a?(Hash)
      end
      validate_chart_data_labels!(opts[:data_labels]) if opts.key?(:data_labels)
      validate_chart_disp_units!(opts[:val_axis_disp_units]) if opts.key?(:val_axis_disp_units)
      validate_chart_disp_units!(opts[:sec_val_axis_disp_units]) if opts.key?(:sec_val_axis_disp_units)
      %i[category_axis value_axis secondary_value_axis secondary_axis series_axis].each do |key|
        next unless opts.key?(key)

        validate_chart_axis!(opts[key])
        opts[key] = normalize_drawing_box_colors!(opts[key], "chart #{key}") if opts[key].is_a?(Hash)
      end
      %i[plot_area chart_space].each do |key|
        opts[key] = normalize_drawing_box_colors!(opts[key], "chart #{key}") if opts[key].is_a?(Hash)
      end
      validate_chart_layout!(opts[:plot_area_layout]) if opts.key?(:plot_area_layout)
      validate_chart_layout!(opts[:plot_area][:layout]) if opts[:plot_area].is_a?(Hash) && opts[:plot_area].key?(:layout)
      validate_chart_layout!(opts[:title_layout]) if opts.key?(:title_layout)
      validate_chart_layout!(opts[:title][:layout]) if opts[:title].is_a?(Hash) && opts[:title].key?(:layout)
      validate_enum_fields!(opts[:print_settings][:page_setup], { orientation: :orientation }) if opts[:print_settings].is_a?(Hash) && opts[:print_settings][:page_setup].is_a?(Hash)
      if opts[:pivot_fmts].is_a?(Array)
        opts[:pivot_fmts].each { |pf| validate_chart_marker!(pf[:marker]) if pf.is_a?(Hash) && pf.key?(:marker) }
      end
      if opts[:series].is_a?(Array)
        opts[:series] = opts[:series].map do |ser|
          validate_chart_series!(ser)
          normalize_chart_series_colors!(ser)
        end
      end
      opts
    end

    # Validates enum values in +opts+ against canonical Symbols in {Elements::Enums}.
    #
    # @param opts [Hash]
    # @param mapping [Hash{Symbol => Symbol}] Field-to-enum-category map.
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] opts, Hash[Symbol, Symbol] mapping) -> Hash[Symbol, untyped]
    def self.validate_enum_fields!(opts, mapping)
      mapping.each do |field, category|
        next unless opts.key?(field)

        Elements::Enums.normalize_input!(category, opts[field], name: field)
      end
      opts
    end

    # Validates font and fill enum keys inside a style or conditional-formatting options hash.
    # Allows boolean +true+/+false+ toggles on +:underline+.
    #
    # @param hash [Hash] Options hash to validate in-place.
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] hash) -> Hash[Symbol, untyped]
    def self.validate_font_fill_enums!(hash)
      if hash.key?(:underline)
        u = hash[:underline]
        hash[:underline] = Elements::Enums.normalize_input!(:underline, u, name: :underline) unless [true, false].include?(u)
      end
      validate_enum_fields!(hash, FONT_FILL_STYLE_ENUMS)
      hash
    end

    # Extracts a differential format (dxf) hash from a conditional formatting rule hash.
    # Mutates the rule hash by deleting extracted font and fill keys.
    #
    # @param rule [Hash]
    # @return [Hash, nil]
    #: (Hash[Symbol, untyped] rule) -> Hash[Symbol, untyped]?
    def self.extract_dxf_from_rule!(rule)
      font = (rule.delete(:font) || {}).dup
      font[:color] = rule.delete(:font_color) if rule.key?(:font_color)
      font[:bold] = rule.delete(:bold) if rule.key?(:bold)
      font[:italic] = rule.delete(:italic) if rule.key?(:italic)
      font[:underline] = rule.delete(:underline) if rule.key?(:underline)
      font[:size] = rule.delete(:font_size) if rule.key?(:font_size)
      font[:name] = rule.delete(:font_name) if rule.key?(:font_name)
      font[:color] = Elements::Color.normalize(font[:color]) if font.key?(:color)
      validate_font_fill_enums!(font) unless font.empty?

      fill = (rule.delete(:fill) || {}).dup
      if rule.key?(:fill_color)
        fill[:pattern] = :solid
        fill[:fg_color] = rule.delete(:fill_color)
      end
      fill[:fg_color] = Elements::Color.normalize(fill[:fg_color]) if fill.key?(:fg_color)
      fill[:bg_color] = Elements::Color.normalize(fill[:bg_color]) if fill.key?(:bg_color)
      validate_font_fill_enums!(fill) unless fill.empty?

      dxf = {}
      dxf[:font] = font unless font.empty?
      dxf[:fill] = fill unless fill.empty?
      dxf.empty? ? nil : dxf
    end

    # Normalizes conditional format arguments (sqref, coordinate targeting, types, operators, color scales, icon sets).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [ConditionalFormatBuilder]
    # @return [Array<Hash>]
    #: (?String? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_conditional_format(sqref = nil, **opts)
      if block_given?
        builder = ConditionalFormatBuilder.new(sqref, **opts)
        yield builder
        opts = builder.to_h
      else
        opts = opts.empty? ? {} : validate_allowed_keywords(opts, allowed: CONDITIONAL_FORMAT_KEYS, context: "conditional_format")
      end
      sqref = opts.delete(:sqref) || sqref

      # Determine sqrefs
      sqrefs = []
      has_coords = opts.key?(:columns) || opts.key?(:rows)
      if sqref.nil? && has_coords
        cols_val = opts.delete(:columns)
        raw_cols = cols_val || 0

        rows_val = opts.delete(:rows)
        raw_rows = rows_val || (0...Xlsxrb::MAX_ROW)

        except_rows = opts.delete(:except_rows)

        col_indices = normalize_column_indices(raw_cols)
        col_runs = compress_runs(col_indices)
        row_runs = compress_runs(raw_rows)
        row_runs = row_runs.flat_map { |s, e| complement_runs(except_rows, s, e) } if except_rows
        sqrefs = chunked_sqrefs(col_runs, row_runs)
      elsif sqref
        opts.delete(:columns)
        opts.delete(:rows)
        opts.delete(:except_rows)
        str_sqref = validate_sqref!(sqref, context: "conditional format")
        refs = str_sqref.split
        sqrefs = if refs.size > Xlsxrb::MAX_REFS_PER_VALIDATION
                   refs.each_slice(Xlsxrb::MAX_REFS_PER_VALIDATION).map { |chunk| chunk.join(" ") }
                 else
                   [str_sqref]
                 end
      end

      raise ArgumentError, "conditional format sqref or coordinates (columns/rows) must be provided" if sqrefs.empty?

      # Infer rule type if not explicitly provided
      if opts[:type].nil?
        if opts[:time_period]
          opts[:type] = :time_period
        elsif opts[:rank]
          opts[:type] = :top10
        elsif !opts[:above_average].nil? || !opts[:equal_average].nil? || opts[:std_dev]
          opts[:type] = :above_average
        elsif opts[:text]
          opts[:type] = :contains_text
        end
      end

      validate_enum_fields!(opts, CONDITIONAL_FORMAT_ENUMS)
      validate_font_fill_enums!(opts)
      validate_font_fill_enums!(opts[:font]) if opts[:font].is_a?(Hash)
      validate_font_fill_enums!(opts[:fill]) if opts[:fill].is_a?(Hash)
      if opts[:dxf].is_a?(Hash)
        dxf_h = opts[:dxf]
        validate_font_fill_enums!(dxf_h[:font]) if dxf_h[:font].is_a?(Hash)
        validate_font_fill_enums!(dxf_h[:fill]) if dxf_h[:fill].is_a?(Hash)
      end

      if opts.key?(:formula) || opts.key?(:formulas)
        raw_formula = opts.key?(:formulas) ? opts.delete(:formulas) : opts.delete(:formula)
        opts.delete(:formula)
        opts[:formulas] = Array(raw_formula).map(&:to_s) unless raw_formula.nil?
      end
      if opts.key?(:format_id)
        format_id = opts.delete(:format_id)
        opts[:dxf_id] = format_id if opts[:dxf_id].nil?
      end

      # Normalize color_scale
      if opts.key?(:color_scale) || opts[:type] == :color_scale
        raw_cs = opts[:color_scale]
        cs = raw_cs.is_a?(Hash) ? validate_allowed_keywords(raw_cs, allowed: CF_COLOR_SCALE_KEYS, context: "color_scale") : (raw_cs || {}).dup
        colors = cs[:colors] || opts.delete(:colors)
        if colors.is_a?(Array)
          colors = colors.map { |c| Elements::Color.normalize(c) }
          cs[:colors] = colors
          if !cs.key?(:cfvo) || cs[:cfvo].nil?
            cs[:cfvo] = if colors.size == 2
                          [{ type: :min }, { type: :max }]
                        else
                          [{ type: :min }, { type: :percent, val: "50" }, { type: :max }]
                        end
          end
        end
        cs[:cfvo] = normalize_cfvo_list!(cs[:cfvo]) if cs[:cfvo].is_a?(Array)
        opts[:color_scale] = cs unless cs.empty?
      end

      # Normalize data_bar color and cfvo
      if opts[:data_bar].is_a?(Hash)
        db = validate_allowed_keywords(opts[:data_bar], allowed: CF_DATA_BAR_KEYS, context: "data_bar")
        db[:color] = Elements::Color.normalize(db[:color]) if db.key?(:color)
        db[:cfvo] = normalize_cfvo_list!(db[:cfvo]) if db[:cfvo].is_a?(Array)
        opts[:data_bar] = db
      end

      # Normalize icon_set
      if opts.key?(:icon_set) || opts[:type] == :icon_set
        raw_is = opts[:icon_set]
        is = raw_is.is_a?(Hash) ? validate_allowed_keywords(raw_is, allowed: CF_ICON_SET_KEYS, context: "icon_set") : (raw_is || {}).dup
        style_name = is[:icon_set] || opts.delete(:icon_style) || is[:icon_style]
        if style_name
          canonical_style = Elements::Enums.normalize_input!(:cf_icon_set, style_name, name: :icon_style)
          is[:icon_set] = canonical_style
          xml_style = Elements::Enums.to_xml(:cf_icon_set, canonical_style)
          if !is.key?(:cfvo) || is[:cfvo].nil?
            is[:cfvo] = if xml_style.start_with?("4")
                          [
                            { type: :percent, val: "0" },
                            { type: :percent, val: "25" },
                            { type: :percent, val: "50" },
                            { type: :percent, val: "75" }
                          ]
                        elsif xml_style.start_with?("5")
                          [
                            { type: :percent, val: "0" },
                            { type: :percent, val: "20" },
                            { type: :percent, val: "40" },
                            { type: :percent, val: "60" },
                            { type: :percent, val: "80" }
                          ]
                        else
                          [
                            { type: :percent, val: "0" },
                            { type: :percent, val: "33" },
                            { type: :percent, val: "67" }
                          ]
                        end
          end
        end
        is[:cfvo] = normalize_cfvo_list!(is[:cfvo]) if is[:cfvo].is_a?(Array)
        opts[:icon_set] = is unless is.empty?
      end

      sqrefs.map { |ref| opts.merge(sqref: ref) }
    end

    # Validates and normalizes conditional format value object (CFVO) entries.
    #
    # @param cfvos [Array<Hash>]
    # @return [Array<Hash>]
    # @api private
    #: (Array[untyped] cfvos) -> Array[untyped]
    def self.normalize_cfvo_list!(cfvos)
      cfvos.map do |cfvo|
        next cfvo unless cfvo.is_a?(Hash)

        out = cfvo.dup
        out[:type] = Elements::Enums.normalize_input!(:cfvo_type, out[:type], name: :type) if out.key?(:type) && !out[:type].nil?
        out[:val] = out[:val].to_s if out.key?(:val) && !out[:val].nil?
        out
      end
    end

    CF_COLOR_SCALE_KEYS = %i[cfvo colors].freeze
    CF_DATA_BAR_KEYS = %i[cfvo color min_length max_length show_value].freeze
    CF_ICON_SET_KEYS = %i[icon_set icon_style cfvo reverse percent show_value].freeze
    private_constant :CF_COLOR_SCALE_KEYS, :CF_DATA_BAR_KEYS, :CF_ICON_SET_KEYS

    FORBIDDEN_SHEET_CHARS = %r{[\\/?*\[\]:]|[\x00-\x08\x0B\x0C\x0E-\x1F]}
    MAX_SHEET_NAME_LENGTH = 31

    MAX_CELL_TEXT_LENGTH = 32_767

    # Raises ArgumentError if +text+ is longer than a cell holds: 32,767 UTF-16 code units,
    # as Excel counts it (ADR 0011). Text of N UTF-16 code units has at least N bytes, so
    # callers on hot paths call this only for text longer than MAX_CELL_TEXT_LENGTH bytes,
    # which bytesize tells in O(1).
    #
    # @param text [String]
    # @return [void]
    # @raise [ArgumentError]
    #: (String text) -> void
    def self.check_cell_text_length!(text)
      length = Ooxml::Utils.utf16_length(text)
      return if length <= MAX_CELL_TEXT_LENGTH

      raise ArgumentError, "Cell text length #{length} exceeds Excel limit of 32,767 characters, counted in UTF-16 code units as Excel does"
    end

    # Cuts +text+ to the whole characters that fit in a cell: 32,767 UTF-16 code units, as
    # Excel counts them (ADR 0011). Text of 32,767 bytes or fewer always fits and is returned
    # as is, so most text is not counted. Longer text is returned as a new UTF-8 String.
    #
    # @param text [String]
    # @return [String]
    #: (String text) -> String
    def self.truncate_cell_text(text)
      return text if text.bytesize <= MAX_CELL_TEXT_LENGTH

      units = text.encode(Encoding::UTF_16LE).byteslice(0, MAX_CELL_TEXT_LENGTH * 2) #: String
      # A cut between the two code units of a character leaves a lone high surrogate.
      units = units.byteslice(0, units.bytesize - 2) unless units.valid_encoding? #: String
      units.encode(Encoding::UTF_8)
    end

    # Sanitizes a worksheet name to ensure it conforms to Excel constraints within 31 characters.
    # Replaces forbidden characters (\ / ? * [ ] : and control characters),
    # replaces leading/trailing apostrophes, and replaces reserved 'History' with 'History_'.
    #
    # @param name [Object] Desired worksheet name.
    # @param replace_char [String] Replacement character for invalid characters.
    # @return [String] Excel-compliant worksheet name.
    #: (untyped name, ?replace_char: String) -> String
    def self.sanitize_sheet_name(name, replace_char: "_")
      valid_replace = replace_char.instance_of?(String) &&
                      !replace_char.match?(FORBIDDEN_SHEET_CHARS) &&
                      !replace_char.include?("'") &&
                      !replace_char.match?(/\s/) &&
                      Ooxml::Utils.utf16_length(replace_char) <= 1
      unless valid_replace
        Deprecation.warn(
          "Invalid replace_char #{replace_char.inspect} in Xlsxrb.sanitize_sheet_name is deprecated and will raise ArgumentError in 0.3.0; pass a single valid character or \"\".",
          uplevel: nil
        )
      end

      raw = name.to_s.strip
      str = raw.gsub(FORBIDDEN_SHEET_CHARS, replace_char)
      str = str.sub(/\A'+/) { replace_char * Regexp.last_match(0).length }

      # Excel counts the limit in UTF-16 code units (ADR 0011); keep whole characters.
      units = 0
      base = str.each_char.take_while { |char| (units += Ooxml::Utils.utf16_length(char)) <= MAX_SHEET_NAME_LENGTH }.join
      base = base.rstrip
      base = base.sub(/'+\z/) { replace_char * Regexp.last_match(0).length }
      return "Sheet" if base.empty?

      suffix = replace_char.empty? ? "_" : replace_char
      return "#{base}#{suffix}" if base.casecmp?("History")

      base
    end

    # ECMA-376 default page margins applied when building sheets.
    DEFAULT_PAGE_MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }.freeze

    # Normalizes a tab color specification to an {Elements::Color}, or returns nil.
    #
    # @param spec [Elements::Color, String, Symbol, Hash, nil] Tab color specification.
    # @return [Elements::Color, nil]
    #: (untyped spec) -> Elements::Color?
    def self.normalize_tab_color(spec)
      Elements::Color.normalize(spec)
    end

    SPARKLINE_COLOR_KEYS = %i[
      color_series color_negative color_axis color_markers
      color_first color_last color_high color_low
    ].freeze

    # Normalizes sparkline group color options in-place to {Elements::Color}.
    #
    # @param opts [Hash]
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_sparkline_colors!(opts)
      SPARKLINE_COLOR_KEYS.each do |key|
        opts[key] = Elements::Color.normalize(opts[key]) if opts.key?(key)
      end
      opts
    end

    # Normalizes and validates keyword options for {Elements::SheetProperties}.
    #
    # @param opts [Hash] Raw keyword options from +sheet_properties+ or +sheet_properties=+.
    # @return [Hash{Symbol => Object}] Validated property hash.
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_sheet_properties_options(opts)
      normalized = Elements::StrictKeywords.normalize(Elements::SheetProperties, opts)
      normalized[:tab_color] = normalize_tab_color(normalized[:tab_color]) if normalized.key?(:tab_color)
      normalized
    end

    OUTLINE_PROPERTY_KEYS = %i[summary_below summary_right show_outline_symbols apply_styles].freeze
    SORT_STATE_KEYS = %i[ref sort_conditions conditions column_sort case_sensitive sort_method].freeze
    SPARKLINE_GROUP_KEYS = %i[
      type color_series color_negative color_axis color_markers color_first color_last
      color_high color_low sparklines display_empty_cells_as markers high low first
      last negative manual_max manual_min line_weight display_empty max min
    ].freeze
    DEFAULT_FONT_KEYS = %i[name size sz family charset scheme color bold italic strike underline].freeze
    TABLE_KEYS = %i[
      id ref columns name display_name style style_info totals_row totals_row_count totals_row_shown
      header_row_count published comment insert_row insert_row_shift
      header_row_dxf_id data_dxf_id totals_row_dxf_id
      header_row_border_dxf_id table_border_dxf_id totals_row_border_dxf_id
      header_row_cell_style totals_row_cell_style connection_id table_type
      auto_filter show_first_column show_last_column show_row_stripes show_column_stripes
    ].freeze
    TABLE_COLUMN_KEYS = %i[
      id name unique_name formula data_formula calculated_column_formula totals_row_formula
      totals_row_function totals_row_label data_dxf_id totals_row_dxf_id header_row_dxf_id
      data_cell_style header_row_cell_style totals_row_cell_style
    ].freeze
    CONDITIONAL_FORMAT_KEYS = %i[
      sqref columns rows except_rows type operator formula formulas priority dxf dxf_id format_id
      font fill fill_color font_color bold italic underline font_name font_size stop_if_true
      above_average equal_average std_dev rank percent bottom text time_period
      color_scale colors data_bar color icon_set icon_style pivot
    ].freeze
    PIVOT_TABLE_KEYS = %i[
      source_ref row_fields data_fields col_fields column_fields dest_ref destination ref name
      field_names items fields field_attrs cache cache_id sheet
      data_caption data_on_rows row_grand_totals col_grand_totals compact outline show_headers
      source_name grand_total_caption error_caption show_error missing_caption show_missing
      tag indent published created_version updated_version min_refreshable_version pivot_table_style
      cache_save_data cache_enable_refresh cache_refreshed_by cache_refreshed_version
      cache_created_version cache_record_count cache_optimize_memory
      row_page_count col_page_count column_page_count
      first_header_row first_data_row first_data_col
      apply_number_formats apply_border_formats apply_font_formats
      apply_pattern_formats apply_alignment_formats apply_width_height_formats
      multiple_field_filters show_drill show_data_tips enable_drill show_member_property_tips
      item_print_titles field_print_titles preserve_formatting page_over_then_down page_wrap
      compact_data outline_data show_multiple_label show_data_drop_down
      edit_data disable_field_list visual_totals print_drill
    ].freeze
    IMAGE_KEYS = %i[
      file_data extension from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      width_emu height_emu
      edit_as published macro name description title hidden no_change_aspect no_crop
      alpha_mod_fix src_rect rotation line_color line_width locks_with_sheet prints_with_sheet
    ].freeze
    SHAPE_KEYS = %i[
      preset text name description title hidden macro textlink f_locks_text no_grp no_rot
      fill_color fill_alpha fill_color_transforms no_fill gradient_fill pattern_fill
      line_color line_alpha line_color_transforms line_width no_line line_dash line_custom_dash
      line_cap line_align line_compound line_join line_miter_limit head_end tail_end rotation
      text_wrap text_anchor text_vert_overflow text_horz_overflow text_spc_first_last_para
      text_num_col text_spc_col text_rtl_col text_from_word_art text_upright text_compat_ln_spc
      text_force_aa text_warp text_vertical text_insets text_rot adjust_values text_font
      text_end_para_rpr text_def_rpr text_align text_font_align text_def_tab_sz text_indent
      text_anchor_ctr text_spacing text_rtl text_ea_ln_brk text_latin_ln_brk text_hanging_punct
      text_tab_stops text_bullet text_level text_paragraphs autofit
      outer_shadow inner_shadow glow soft_edge reflection blur
      from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      edit_as published locks_with_sheet prints_with_sheet
    ].freeze
    CHART_KEYS = %i[
      type title title_overlay title_font title_fill_color title_no_fill title_line_color
      title_line_width title_line_dash title_rotation auto_title_deleted pivot_fmts
      cat_ref val_ref series legend data_labels
      cat_axis_title val_axis_title
      cat_axis_title_font cat_axis_title_fill cat_axis_title_no_fill
      cat_axis_title_line_color cat_axis_title_line_width cat_axis_title_line_dash cat_axis_title_rotation
      val_axis_title_font val_axis_title_fill val_axis_title_no_fill
      val_axis_title_line_color val_axis_title_line_width val_axis_title_line_dash val_axis_title_rotation
      cat_axis_tick_lbl_pos val_axis_tick_lbl_pos
      cat_axis_major_gridlines val_axis_major_gridlines
      cat_axis_minor_gridlines val_axis_minor_gridlines
      cat_axis_delete val_axis_delete
      cat_axis_orientation val_axis_orientation
      cat_axis_num_fmt val_axis_num_fmt
      cat_axis_major_tick_mark cat_axis_minor_tick_mark
      val_axis_major_tick_mark val_axis_minor_tick_mark
      cat_axis_crosses val_axis_crosses cat_axis_crosses_at val_axis_crosses_at
      cat_axis_tick_lbl_skip cat_axis_tick_mark_skip cat_axis_lbl_offset
      cat_axis_auto cat_axis_lbl_algn cat_axis_no_multi_lvl_lbl
      val_axis_cross_between val_axis_major_unit val_axis_minor_unit
      cat_axis_scaling_max cat_axis_scaling_min val_axis_scaling_max val_axis_scaling_min
      cat_axis_log_base val_axis_log_base val_axis_disp_units
      gap_width gap_depth overlap first_slice_ang first_slice_angle hole_size smooth marker
      scatter_style radar_style bar_shape bubble_3d bubble_scale show_neg_bubbles
      size_represents wireframe grouping bar_dir vary_colors style rounded_corners view_3d
      cat_axis_pos val_axis_pos name description frame_title frame_hidden frame_macro frame_no_grp
      from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      edit_as published locks_with_sheet prints_with_sheet
      plot_vis_only disp_blanks_as show_d_lbls_over_max data_table
      plot_area_fill plot_area_no_fill plot_area_line_color plot_area_line_width
      plot_area_line_dash plot_area_layout
      floor side_wall back_wall drop_lines hi_low_lines ser_lines up_down_bars band_fmts
      of_pie_type split_type split_pos cust_split second_pie_size
      cat_axis_label_rotation val_axis_label_rotation cat_axis_font val_axis_font
      cat_axis_line_color cat_axis_line_width cat_axis_line_dash
      val_axis_line_color val_axis_line_width val_axis_line_dash
      cat_axis_fill cat_axis_no_fill val_axis_fill val_axis_no_fill
      cat_axis_type cat_axis_base_time_unit cat_axis_major_time_unit cat_axis_minor_time_unit
      cat_axis_major_unit cat_axis_minor_unit
      chart_fill chart_no_fill chart_line_color chart_line_width chart_line_dash
      protection print_settings chart_font
      secondary_value_axis secondary_axis category_axis value_axis series_axis
      plot_area chart_space view3d plot_visible_only display_blanks_as show_legend_key
      sec_val_axis_delete sec_val_axis_orientation sec_val_axis_log_base
      sec_val_axis_scaling_max sec_val_axis_scaling_min sec_val_axis_pos
      sec_val_axis_major_gridlines sec_val_axis_minor_gridlines sec_val_axis_title sec_val_axis_num_fmt
      sec_val_axis_title_font sec_val_axis_title_fill sec_val_axis_title_no_fill
      sec_val_axis_title_line_color sec_val_axis_title_line_width sec_val_axis_title_line_dash sec_val_axis_title_rotation
      sec_val_axis_major_tick_mark sec_val_axis_minor_tick_mark sec_val_axis_tick_lbl_pos
      sec_val_axis_line_color sec_val_axis_fill sec_val_axis_no_fill
      sec_val_axis_line_dash sec_val_axis_line_width sec_val_axis_label_rotation sec_val_axis_font
      sec_val_axis_crosses sec_val_axis_crosses_at sec_val_axis_cross_between
      sec_val_axis_major_unit sec_val_axis_minor_unit sec_val_axis_disp_units
      ser_axis_orientation ser_axis_delete ser_axis_pos
      ser_axis_major_tick_mark ser_axis_minor_tick_mark ser_axis_tick_lbl_pos
      ser_axis_tick_lbl_skip ser_axis_tick_mark_skip
    ].freeze

    IMAGE_EXTENSION_ALIASES = { "jpeg" => "jpg", "tif" => "tiff" }.freeze
    PNG_MAGIC = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A].pack("C*").freeze
    JPEG_MAGIC = [0xFF, 0xD8, 0xFF].pack("C*").freeze
    GIF87_MAGIC = "GIF87a".b.freeze
    GIF89_MAGIC = "GIF89a".b.freeze
    BMP_MAGIC = "BM".b.freeze
    RIFF_MAGIC = "RIFF".b.freeze
    WEBP_MAGIC = "WEBP".b.freeze
    TIFF_LE_MAGIC = "II*\x00".b.freeze
    TIFF_BE_MAGIC = "MM\x00*".b.freeze
    WMF_ALDUS_MAGIC = [0xD7, 0xCD, 0xC6, 0x9A].pack("C*").freeze
    WMF_V1_MAGIC = "\x01\x00\x09\x00".b.freeze
    WMF_V2_MAGIC = "\x02\x00\x09\x00".b.freeze
    EMF_RECORD_MAGIC = "\x01\x00\x00\x00".b.freeze
    EMF_SIGNATURE_MAGIC = " EMF".b.freeze
    UTF8_BOM_MAGIC = [0xEF, 0xBB, 0xBF].pack("C*").freeze
    SVG_TAG_MAGIC = "<svg".b.freeze
    XML_DECL_MAGIC = "<?xml".b.freeze
    private_constant :IMAGE_EXTENSION_ALIASES, :PNG_MAGIC, :JPEG_MAGIC, :GIF87_MAGIC, :GIF89_MAGIC,
                     :BMP_MAGIC, :RIFF_MAGIC, :WEBP_MAGIC, :TIFF_LE_MAGIC, :TIFF_BE_MAGIC,
                     :WMF_ALDUS_MAGIC, :WMF_V1_MAGIC, :WMF_V2_MAGIC, :EMF_RECORD_MAGIC,
                     :EMF_SIGNATURE_MAGIC, :UTF8_BOM_MAGIC, :SVG_TAG_MAGIC, :XML_DECL_MAGIC

    # Detects a supported image format extension from binary magic bytes.
    #
    # @param data [String] Raw binary image bytes.
    # @return [String, nil] Canonical lowercase extension (e.g. "png", "jpg", "svg"), or nil if unrecognized.
    #: (String data) -> String?
    def self.detect_image_format(data)
      bytes = data.b
      return "png" if bytes.start_with?(PNG_MAGIC)
      return "jpg" if bytes.start_with?(JPEG_MAGIC)
      return "gif" if bytes.start_with?(GIF87_MAGIC, GIF89_MAGIC)
      return "bmp" if bytes.bytesize >= 14 && bytes.start_with?(BMP_MAGIC)
      return "webp" if bytes.bytesize >= 12 && bytes.start_with?(RIFF_MAGIC) && bytes.byteslice(8, 4) == WEBP_MAGIC
      return "tiff" if bytes.start_with?(TIFF_LE_MAGIC, TIFF_BE_MAGIC)
      return "wmf" if bytes.start_with?(WMF_ALDUS_MAGIC, WMF_V1_MAGIC, WMF_V2_MAGIC)
      return "emf" if bytes.bytesize >= 44 && bytes.start_with?(EMF_RECORD_MAGIC) && bytes.byteslice(40, 4) == EMF_SIGNATURE_MAGIC

      head = bytes.byteslice(0, 512)
      head = head.byteslice(3..) if head.start_with?(UTF8_BOM_MAGIC)
      head = head.lstrip
      return "svg" if head.start_with?(SVG_TAG_MAGIC) || (head.start_with?(XML_DECL_MAGIC) && head.include?(SVG_TAG_MAGIC))

      nil
    end

    # Reads binary image bytes from a String, Pathname, or readable IO.
    #
    # A String is always treated as raw image bytes and never as a file path (ADR 0012).
    #
    # @param input [String, Pathname, IO, StringIO] Image source.
    # @param context [String] Method label used in error messages.
    # @return [String] Non-empty binary image bytes.
    # @raise [ArgumentError] If +input+ is unsupported or empty.
    # @api private
    #: (untyped input, ?context: String) -> String
    def self.read_image_bytes(input, context: "image")
      bytes = if input.is_a?(String)
                input
              elsif input.is_a?(Pathname)
                input.binread
              elsif input.respond_to?(:read)
                input.read
              else
                raise ArgumentError, "#{context} data must be a non-empty binary String, Pathname, or readable IO"
              end
      raise ArgumentError, "#{context} data must be a non-empty binary String, Pathname, or readable IO" unless bytes.is_a?(String) && !bytes.empty?

      bytes.b
    end

    # Validates binary image bytes against supported magic-byte signatures and an optional extension.
    #
    # @param data [String, Pathname, IO, StringIO] Non-empty image data or readable source.
    # @param extension [String, Symbol, nil] Optional expected image extension; auto-detected when nil.
    # @param context [String] Method label used in error messages.
    # @return [Array(String, String)] Normalized +[extension, content_type]+ pair.
    # @raise [ArgumentError] If +data+ is empty/invalid, unrecognized, or disagrees with +extension+.
    #: (untyped data, ?extension: (String | Symbol)?, ?context: String) -> [String, String]
    def self.normalize_image_format(data, extension: nil, context: "image")
      bytes = read_image_bytes(data, context: context)
      detected = detect_image_format(bytes)
      raise ArgumentError, "Unrecognized #{context} data: bytes do not match a supported image format (PNG, JPEG, GIF, BMP, WebP, TIFF, EMF, WMF, SVG)" if detected.nil?

      final_ext = if extension.nil?
                    detected
                  else
                    normalized_ext = extension.to_s.delete_prefix(".").downcase
                    raise ArgumentError, "Invalid image extension: #{extension.inspect}" unless Elements::Image::MIME_TYPES.key?(normalized_ext)

                    canonical_ext = IMAGE_EXTENSION_ALIASES.fetch(normalized_ext, normalized_ext)
                    raise ArgumentError, "Image extension #{extension.inspect} does not match detected image format #{detected.inspect}" if canonical_ext != detected

                    normalized_ext
                  end

      [final_ext, Elements::Image::MIME_TYPES.fetch(final_ext)]
    end

    # Normalizes a header/footer VML image specification into a canonical Hash.
    #
    # A String +data+ is always treated as raw binary image bytes and never as a file path (ADR 0012).
    #
    # @param data [String, Pathname, IO, StringIO] Non-empty image data or readable source.
    # @param position [Symbol] Header/footer slot (:left_header, :center_header, :right_header,
    #   :left_footer, :center_footer, :right_footer, *_even, *_first).
    # @param extension [String, Symbol, nil] Optional expected image extension; auto-detected when nil.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +data+ is empty/invalid, unrecognized, mismatches +extension+, or +position+ is invalid.
    #: (untyped data, ?position: Symbol, ?extension: (String | Symbol)?) -> Hash[Symbol, untyped]
    def self.normalize_header_footer_image(data, position: :left_header, extension: nil)
      bytes = read_image_bytes(data, context: "header_footer_image")
      final_ext, content_type = normalize_image_format(bytes, extension: extension, context: "header_footer_image")

      canonical_pos = Elements::Enums.normalize_input!(:header_footer_position, position, name: :position) ||
                      raise(ArgumentError, "Invalid header_footer_image position: #{position.inspect}")

      {
        position: canonical_pos,
        extension: final_ext,
        data: bytes,
        content_type: content_type
      }
    end

    # Symbolizes keys and validates +opts+ against an {Elements::StrictKeywords} metadata class.
    #
    # @param klass [Class] Target Elements metadata class.
    # @param opts [Hash] Raw keyword options.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Class klass, Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.validate_strict_keywords(klass, opts)
      Elements::StrictKeywords.normalize(klass, opts.transform_keys(&:to_sym))
    end

    # Symbolizes keys and validates that every key in +opts+ belongs to +allowed+.
    #
    # @param opts [Hash] Raw keyword options.
    # @param allowed [Array<Symbol>] Permitted keyword symbols.
    # @param context [String] Context label used in error messages.
    # @param aliases [Hash{Symbol => Symbol}] Deprecated/renamed keys to hint when rejected.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts, allowed: Array[Symbol], context: String, ?aliases: Hash[Symbol, Symbol]) -> Hash[Symbol, untyped]
    def self.validate_allowed_keywords(opts, allowed:, context:, aliases: {})
      sym_opts = opts.transform_keys(&:to_sym)
      sym_opts.each_key do |key|
        next if allowed.include?(key)

        message = "unknown keyword: #{key.inspect} for #{context}"
        if aliases.key?(key)
          message << "; use #{aliases[key].inspect}"
        elsif (suggestion = closest_name(key, allowed))
          message << "; did you mean #{suggestion.to_sym.inspect}?"
        end
        raise ArgumentError, message
      end
      sym_opts
    end

    # Normalizes and validates keyword options for {Elements::AppProperties}, mapping +:application+ to +:app_name+.
    #
    # @param opts [Hash] Raw application property options.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_app_properties(opts)
      mapped = {} #: Hash[Symbol, untyped]
      opts.each do |k, v|
        sym = k.to_sym
        mapped[sym == :application ? :app_name : sym] = v
      end
      Elements::StrictKeywords.normalize(Elements::AppProperties, mapped)
    end

    # Resolves a pivot table field given as a 0-based index or as a name in +field_names+.
    #
    # @param field [Integer, String, Symbol] 0-based field index or field name.
    # @param field_names [Array<String>, nil] Optional field names list.
    # @return [Integer]
    # @raise [ArgumentError] If a field name is passed without +field_names+ or is missing from +field_names+.
    #: (untyped field, untyped field_names) -> Integer
    def self.resolve_pivot_field(field, field_names)
      return field if field.is_a?(Integer)
      raise ArgumentError, "pivot table field #{field.inspect} is a name; pass field_names: to resolve it" unless field_names

      index = field_names.index(field.to_s)
      raise ArgumentError, "pivot table field #{field.inspect} is not in field_names #{field_names.inspect}" unless index

      index
    end

    PIVOT_DATA_FIELD_KEYS = %i[field name subtotal num_fmt_id show_data_as base_field base_item].freeze

    # Normalizes a pivot table data field to a Hash with an Integer +:field+.
    #
    # @param data_field [Hash, String, Integer] Data field specification.
    # @param field_names [Array<String>, nil] Optional field names list.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +:field+ is missing, an unknown key or invalid subtotal is given, or field resolution fails.
    #: (untyped data_field, untyped field_names) -> Hash[Symbol, untyped]
    def self.resolve_pivot_data_field(data_field, field_names)
      data_field = { field: data_field } unless data_field.is_a?(Hash)
      data_field = validate_allowed_keywords(
        data_field,
        allowed: PIVOT_DATA_FIELD_KEYS,
        context: "pivot_table data_fields",
        aliases: { fld: :field }
      )

      field = data_field[:field]
      raise ArgumentError, "pivot table data field #{data_field.inspect} needs field:" if field.nil?

      field_idx = resolve_pivot_field(field, field_names)
      subtotal = if data_field[:subtotal].nil?
                   :sum
                 else
                   Elements::Enums.normalize_input!(:data_consolidate_function, data_field[:subtotal], name: :subtotal)
                 end
      subtotal_xml = Elements::Enums.to_xml(:data_consolidate_function, subtotal)
      caption = data_field[:name] || "#{subtotal_xml[0].upcase}#{subtotal_xml[1..]} of #{field_names ? field_names[field_idx] : "Field#{field_idx + 1}"}"
      data_field.merge(field: field_idx, name: caption, subtotal: subtotal)
    end

    # Normalizes and validates pivot table options, resolving field names to 0-based indices.
    #
    # @param source_ref [String, nil] Source data range.
    # @param row_fields [Array] Row axis field indices or names.
    # @param data_fields [Array] Data aggregation field hashes or names.
    # @param column_fields [Array, nil] Column axis field indices or names.
    # @param ref [String, nil] Target cell for pivot table top-left corner.
    # @param name [String, nil] Pivot table name.
    # @param field_names [Array<String>, nil] Optional field names list.
    # @param items [Hash, nil] Optional field items map.
    # @param opts [Hash] Additional pivot table options.
    # @return [Hash{Symbol => Object}]
    #: (untyped source_ref, row_fields: untyped, data_fields: untyped, ?column_fields: untyped, ?ref: untyped, ?name: untyped, ?field_names: untyped, ?items: untyped, **untyped opts) -> Hash[Symbol, untyped]
    def self.normalize_pivot_table_options(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts)
      opts = opts.empty? ? {} : validate_allowed_keywords(opts, allowed: PIVOT_TABLE_KEYS, context: "pivot_table")
      validate_pivot_source_ref!(source_ref)
      validate_cell_range!(ref, context: "pivot_table ref") unless ref.nil?
      validate_cell_range!(opts[:dest_ref], context: "pivot_table dest_ref") if opts.key?(:dest_ref) && !opts[:dest_ref].nil?
      validate_cell_range!(opts[:destination], context: "pivot_table destination") if opts.key?(:destination) && !opts[:destination].nil?
      r_fields = row_fields.map { |f| resolve_pivot_field(f, field_names) }
      c_fields = (column_fields || []).map { |f| resolve_pivot_field(f, field_names) }
      d_fields = data_fields.map { |df| resolve_pivot_data_field(df, field_names) }
      target_ref = ref || "E1"
      {
        source_ref: source_ref, row_fields: r_fields,
        data_fields: d_fields, column_fields: c_fields,
        ref: target_ref, destination: target_ref, name: name,
        field_names: field_names, items: items
      }.merge(opts)
    end
  end
end
