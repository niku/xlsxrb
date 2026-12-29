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
      coordinates = case ref when String then cell_coordinates(ref) end
      raise ArgumentError, "Invalid #{context} cell reference: #{ref.inspect}" unless coordinates

      ref
    end

    # Returns the reference of a cell that a caller gives, as a file holds it: "a1", "$A$1", and :A1
    # are "A1". Every method of the DSL that takes a reference reads it with this, {range_ref!},
    # {sqref!}, or {print_area!}, so that each of them takes the same forms.
    #
    # @param ref [Object] The reference, a String or a Symbol.
    # @param context [String] Calling API name for error messages.
    # @return [String]
    # @raise [ArgumentError] If +ref+ is not a cell of a sheet.
    # @api private
    #: (untyped ref, context: String) -> String
    def self.cell_ref!(ref, context:)
      canonical_cell(ref) || raise(ArgumentError, "Invalid #{context} cell reference: #{ref.inspect}")
    end

    # Returns the reference of a cell or a range that a caller gives, as {cell_ref!} does for a cell.
    #
    # @param range [Object] The reference, a String or a Symbol.
    # @param context [String] Calling API name for error messages.
    # @return [String]
    # @raise [ArgumentError] If +range+ is neither a cell nor a range of a sheet.
    # @api private
    #: (untyped range, context: String) -> String
    def self.range_ref!(range, context:)
      canonical_range(range) || raise(ArgumentError, "Invalid #{context} range: #{range.inspect}")
    end

    # Returns the space-separated references that a caller gives, each as {range_ref!} returns it.
    #
    # @param sqref [Object] The references, a String or a Symbol.
    # @param context [String] Calling API name for error messages.
    # @return [String]
    # @raise [ArgumentError] If there is no reference, or one is neither a cell nor a range of a sheet.
    # @api private
    #: (untyped sqref, context: String) -> String
    def self.sqref!(sqref, context:)
      refs = case sqref when String, Symbol then sqref.to_s.split end
      raise ArgumentError, "Invalid #{context} sqref: #{sqref.inspect}" if refs.nil? || refs.empty?

      refs.map { |ref| range_ref!(ref, context: context) }.join(" ")
    end

    # Returns the comma-separated areas of a print area that a caller gives, each as {range_ref!}
    # returns it.
    #
    # @param range [Object] The areas, a String or a Symbol.
    # @return [String]
    # @raise [ArgumentError] If there is no area, or one is neither a cell nor a range of a sheet.
    # @api private
    #: (untyped range) -> String
    def self.print_area!(range)
      areas = case range when String, Symbol then range.to_s.split(",", -1) end
      raise ArgumentError, "Invalid print_area range: #{range.inspect}" if areas.nil? || areas.empty?

      areas.map { |area| canonical_run(area) || range_ref!(area.strip, context: "print_area") }.join(",")
    end

    # Returns a range of whole columns or rows as "A:C" or "1:5", or nil if +text+ is none of a sheet.
    #
    # @api private
    #: (untyped text) -> String?
    def self.canonical_run(text)
      first, last = text.to_s.delete("$ ").upcase.match(/\A([A-Z]{1,3}|[1-9]\d{0,6}):([A-Z]{1,3}|[1-9]\d{0,6})\z/)&.captures
      return unless first && last

      numbers = [first, last].map { |edge| edge.to_i.positive? }
      inside = [first, last].all? { |edge| edge.to_i.positive? ? edge.to_i <= 1_048_576 : Elements::Cell._column_index(edge) < 16_384 }
      "#{first}:#{last}" if numbers.uniq.size == 1 && inside
    end

    # Returns the text of a print area for the value of its defined name: its areas without the name of
    # the sheet, or a value that is no list of areas, such as a formula that computes one, as it is.
    #
    # @api private
    #: (String formula) -> String
    def self.print_area_text(formula)
      areas = reference_areas(formula)
      areas.all? { |area| canonical_run(area) || canonical_range(area) } ? areas.join(",") : formula
    end

    # Returns +ref+ as "A1", or nil unless it is a cell of a sheet.
    #
    # @api private
    #: (untyped ref) -> String?
    def self.canonical_cell(ref)
      row, column = cell_coordinates(relative_reference(ref))
      "#{Elements::Cell._column_letter(column)}#{row + 1}" if row
    end

    # Returns +range+ as "A1" or "A1:B2", or nil unless it is a cell or a range of a sheet.
    #
    # @api private
    #: (untyped range) -> String?
    def self.canonical_range(range)
      case range
      when String, Symbol
        first, colon, last = range.to_s.partition(":")
        cells = (colon.empty? ? [first] : [first, last]).map { |cell| canonical_cell(cell) }
        cells.join(":") unless cells.include?(nil)
      end
    end

    # Returns the 0-based row and column of the A1 cell reference +ref+, or nil unless it is inside the bounds of a sheet.
    #
    # @api private
    #: (String? ref) -> [Integer, Integer]?
    def self.cell_coordinates(ref)
      coordinates = Elements::Cell._parse_ref(ref)
      coordinates if coordinates && Elements::Cell.valid_coordinates?(*coordinates)
    end

    # Warns that a function of {Xlsxrb} was given coordinates outside a worksheet, which 0.4.0 rejects.
    # Only these functions check, once per call: the readers and writers of cells do not go through them.
    #
    # @param function [String] Name of the function.
    # @param ref [String, Symbol] The cell, range, or column outside a worksheet, as a reference.
    # @return [nil]
    # @api private
    #: (String function, String | Symbol ref) -> nil
    def self.warn_outside_worksheet(function, ref)
      Deprecation.warn("#{ref} is outside a worksheet, whose last cell is XFD1048576 (row index 1048575, column index 16383). " \
                       "Xlsxrb.#{function} will raise ArgumentError for it in version 0.4.0.", uplevel: nil)
    end

    # Returns the coordinates of the two cells that the A1 reference or range +range+ names
    # (the same cell twice for a single reference), or nil if it is invalid.
    #
    # @api private
    #: (untyped range) -> [[Integer, Integer], [Integer, Integer]]?
    def self.range_corners(range)
      case range
      when String
        first, colon, last = range.partition(":")
        corners = [first, colon.empty? ? first : last].map { |ref| cell_coordinates(ref) } #: untyped
        corners unless corners.include?(nil)
      end
    end

    # Validates a single A1 cell reference or range (e.g. "A1" or "A1:B10") against Excel bounds.
    #
    # @param range [Object] Cell reference or range to validate.
    # @param context [String] Calling API name for error messages.
    # @return [String] The validated range string.
    # @raise [ArgumentError] If +range+ is not a valid in-bounds A1 cell reference or range.
    #: (untyped range, context: String) -> String
    def self.validate_cell_range!(range, context:)
      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" unless range_corners(range)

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

    # Returns the hyperlinks of +links+, the Hashes that hyperlink keeps for a sheet, by the
    # reference of their cell, as a worksheet holds them. A later link of a cell replaces an earlier one.
    #
    # @api private
    #: (Array[Hash[Symbol, untyped]] links) -> Hash[String, Elements::Hyperlink]
    def self.hyperlinks_by_ref(links)
      links.to_h do |link|
        ref = link.fetch(:cell)
        [ref, Elements::Hyperlink.new(**link.slice(:url, :display, :tooltip, :location), ref: ref)]
      end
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

      raise ArgumentError, "Invalid #{context} range: #{range.inspect}" if range.empty? || range.end_with?(",")
      return range if range.include?("(") # A formula that a file has for its print area.

      # String#split returns its receiver when it is given a block.
      range.split(",") do |segment|
        cleaned = segment.strip.delete("$")
        validate_cell_range!(cleaned, context: context) unless canonical_run(cleaned)
      end
    end

    # Returns the source range of a pivot table that a caller gives, with the range after the name
    # of the sheet as {range_ref!} returns it: "S!$a$1:$b$4" is "S!A1:B4".
    #
    # @param source_ref [Object] The range, a String or a Symbol, with or without the name of a sheet.
    # @return [String]
    # @raise [ArgumentError] If +source_ref+ is not a range, or the name of the sheet is empty.
    # @api private
    #: (untyped source_ref) -> String
    def self.pivot_source_ref!(source_ref)
      sheet, bang, range = case source_ref when String, Symbol then source_ref.to_s.rpartition("!") end
      raise ArgumentError, "Invalid pivot_table source_ref: #{source_ref.inspect}" if range.nil? || (bang == "!" && (sheet.empty? || range.empty?))

      "#{sheet}#{bang}#{range_ref!(range, context: "pivot_table source_ref")}"
    end

    # The columns and the rows that a drawing covers when its end is not given.
    DRAWING_SIZES = { chart: [10, 15].freeze, image: [5, 10].freeze, shape: [5, 5].freeze }.freeze
    private_constant :DRAWING_SIZES

    # The keywords of the place of a drawing.
    DRAWING_PLACE_KEYS = %i[from_column from_row to_column to_row from_column_offset from_row_offset to_column_offset to_row_offset].freeze
    # The largest extent of a drawing in English Metric Units (ST_PositiveCoordinate).
    MAX_DRAWING_SIZE = 27_273_042_316_900
    private_constant :DRAWING_PLACE_KEYS, :MAX_DRAWING_SIZE

    # Returns the options of a drawing that a builder is given, with its place, after checking them.
    #
    # @param kind [Symbol] :chart, :image, or :shape.
    # @param options [Hash{Symbol => Object}]
    # @return [Hash{Symbol => Object}] The options as {placed_drawing} returns them.
    # @raise [ArgumentError] If the place is not one of a sheet, or a size is no size or is given alone.
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.place_drawing!(kind, options)
      width, height = %i[width_emu height_emu].map { |name| drawing_size!(kind, name, options[name]) }
      raise ArgumentError, "#{kind} width_emu and height_emu must both be provided together" if width.nil? != height.nil?

      place = placed_drawing(kind, options)
      if one_cell_drawing?(place)
        warn_unplaced_end(kind, options)
        place = place.except(:to_column_offset, :to_row_offset, :edit_as)
      end
      validate_drawing_anchor!(to_column: nil, to_row: nil, **place.slice(*DRAWING_PLACE_KEYS), context: kind.to_s)
      place
    end

    # Returns +value+, the width or the height that a drawing is given.
    #
    # @raise [ArgumentError] If +value+ is no size.
    # @api private
    #: (Symbol kind, Symbol name, untyped value) -> Integer?
    def self.drawing_size!(kind, name, value)
      return value if value.nil? || (value.is_a?(Integer) && value.between?(0, MAX_DRAWING_SIZE))

      raise ArgumentError, "Invalid #{kind} #{name}: #{value.inspect} (expected non-negative Integer)"
    end

    # Warns about the options of the end of a drawing that has a size in place of an end.
    #
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] options) -> void
    def self.warn_unplaced_end(kind, options)
      unwritten = %i[to_column_offset to_row_offset].reject { |name| [nil, 0].include?(options[name]) }
      unwritten << :edit_as unless [nil, :one_cell].include?(options[:edit_as])
      unwritten.each do |name|
        warn_unwritten_value("#{name}: #{options[name].inspect} of #{kind} is not written for a drawing with width_emu: and height_emu: and without to_column: and to_row:")
      end
    end

    # Returns the +error+ that a value of a row raised, with the cell in its message unless it is there.
    #
    # @api private
    #: (ArgumentError error, Integer? row_index, Integer? column_index) -> ArgumentError
    def self.error_in_cell(error, row_index, column_index)
      message = error.message
      return error if row_index.nil? || column_index.nil? || message.include?("cell ") || !message.start_with?("Cell text", "Date ")

      ArgumentError.new("#{message} (cell #{Elements::Cell._column_letter(column_index)}#{row_index + 1})")
    end

    # Returns the error for +value+, which a cell cannot hold, with what to give in its place.
    #
    # @param value [Object]
    # @param cell [String, nil] The reference of the cell.
    # @return [ArgumentError]
    # @api private
    #: (untyped value, String? cell) -> ArgumentError
    def self.unsupported_cell_value(value, cell)
      problem = case value
                when Hash then "Hash cell values are not supported; pass Xlsxrb.formula(...) or Elements::Formula.new(...) for formulas"
                when Array then "Array cell values are not supported; pass Xlsxrb.rich_text(...) or Elements::RichText.new(...) for rich text"
                when Elements::Hyperlink then "An Elements::Hyperlink is no value of a cell; give the text to show, and the link to hyperlink of the sheet with the reference of the cell"
                when Elements::Cell then "An Elements::Cell is no value of a cell; give its value, as cell.value or row.values"
                when Float, BigDecimal then "Non-finite #{value.class} #{value} is not supported in XLSX"
                else
                  shown = value.inspect
                  "Invalid cell value type or value: #{value.class} for value #{shown.length > 100 ? "#{shown[0, 100]}..." : shown}; give its text, such as value.to_s, or a number"
                end
      ArgumentError.new(cell ? "#{problem} (cell #{cell})" : problem)
    end

    # Returns whether a drawing has a size and no end, which a file holds as a one-cell anchor.
    #
    # @api private
    #: (Hash[Symbol, untyped] options) -> bool
    def self.one_cell_drawing?(options)
      options[:to_column].nil? && options[:to_row].nil? && !options[:width_emu].nil? && !options[:height_emu].nil?
    end

    # Returns the attributes that +changes+ to a drawing clear: a size is written for a drawing
    # without an end, so a new size takes the place of the end that the drawing has.
    #
    # @param changes [Hash{Symbol => Object}] The keywords given to with.
    # @param held [Hash{Symbol => Object}] What the drawing holds.
    # @return [Hash{Symbol => nil}]
    # @api private
    #: (Hash[Symbol, untyped] changes, Hash[Symbol, untyped] held) -> Hash[Symbol, nil]
    def self.resized_drawing(changes, held)
      size = changes.slice(:width_emu, :height_emu).compact
      return {} if size.empty? || changes.key?(:to_column) || changes.key?(:to_row)

      if held.slice(:width_emu, :height_emu).compact.merge(size).size < 2
        other = size.key?(:width_emu) ? "height_emu" : "width_emu"
        warn_unwritten_value("#{size.keys[0]}: #{size.values[0].inspect} is not written for a drawing that ends at a cell; give #{other}: too")
        return {}
      end

      (%i[to_column to_row to_column_offset to_row_offset] | (held.key?(:edit_as) ? %i[edit_as] : [])).to_h { |name| [name, nil] }
    end

    # Returns the options of a drawing with its place: a start that is not given is the first column
    # or row, and an end that is not given is the end of a drawing at the start of the sheet, or, for
    # a drawing that starts there or after it, as many columns or rows after its start. A drawing
    # with a size and without an end stays without one.
    #
    # @param kind [Symbol] :chart, :image, or :shape.
    # @param options [Hash{Symbol => Object}]
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.placed_drawing(kind, options)
      given = options.slice(:from_column, :from_row, :to_column, :to_row).compact
      placed = options.except(:to_column, :to_row).merge({ from_column: 0, from_row: 0 }, given)
      return placed if one_cell_drawing?(options)

      columns, rows = DRAWING_SIZES.fetch(kind)
      { to_column: drawing_end(given[:from_column], columns, MAX_COLUMN), to_row: drawing_end(given[:from_row], rows, MAX_ROW), **placed }
    end

    # Returns the end of a drawing of +size+ columns or rows that starts at +start+, of which a sheet has +limit+.
    #
    # @api private
    #: (untyped start, Integer size, Integer limit) -> Integer
    def self.drawing_end(start, size, limit)
      start.is_a?(Integer) && start >= size ? [start + size, limit - 1].min : size
    end

    # Returns the box of the comment on +cell+ with what is not given, or an empty Hash for a comment
    # that gives nothing of it. A start that is not given is the one of the box that Excel draws, and
    # so is an end, which moves with the start.
    #
    # @param cell [String] The cell, as {cell_ref!} returns it.
    # @param box [Hash{Symbol => Object}] The eight keywords of the box.
    # @return [Hash{Symbol => Integer}]
    # @raise [ArgumentError] If a value is no Integer of a sheet, or the end is before the start.
    # @api private
    #: (String cell, Hash[Symbol, untyped] box) -> Hash[Symbol, untyped]
    def self.comment_box(cell, box)
      box = box.compact
      return {} if box.empty?

      row, column = Elements::Cell._parse_ref(cell)
      default = Elements::Comment.default_anchor(column, row)
      starts = { from_column: default[0], from_column_offset: default[1], from_row: default[2], from_row_offset: default[3], **box }
      starts[:from_column_offset] = 0 if box[:from_column] && !box[:from_column_offset]
      starts[:from_row_offset] = 0 if box[:from_row] && !box[:from_row_offset]
      box = {
        to_column: comment_end(starts[:from_column], default[4] - default[0], MAX_COLUMN), to_column_offset: box[:to_column] ? 0 : default[5],
        to_row: comment_end(starts[:from_row], default[6] - default[2], MAX_ROW), to_row_offset: box[:to_row] ? 0 : default[7], **starts
      }
      validate_drawing_anchor!(**box, context: "comment")
      box
    end

    # Returns the end of a box of +size+ columns or rows from +start+, of which a sheet has +limit+.
    #
    # @api private
    #: (untyped start, Integer size, Integer limit) -> untyped
    def self.comment_end(start, size, limit)
      start.is_a?(Integer) ? [start + size, limit - 1].min : start
    end

    # Validates two-cell drawing anchor coordinates and optional EMU offsets.
    #
    # @raise [ArgumentError] If coordinates are negative, non-Integer, or inverted (from > to).
    #: (from_column: untyped, from_row: untyped, to_column: untyped, to_row: untyped, context: String, ?from_column_offset: untyped, ?from_row_offset: untyped, ?to_column_offset: untyped, ?to_row_offset: untyped) -> void
    def self.validate_drawing_anchor!(from_column:, from_row:, to_column:, to_row:, context:, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil)
      to_column = from_column if to_column.nil?
      to_row = from_row if to_row.nil?
      { from_column: from_column, to_column: to_column }.each do |name, value|
        validate_anchor_number!(name, value, context)
        raise ArgumentError, "Invalid #{context} #{name}: #{value} exceeds Excel limit of #{MAX_COLUMN} columns" if value >= MAX_COLUMN
      end
      { from_row: from_row, to_row: to_row }.each do |name, value|
        validate_anchor_number!(name, value, context)
        raise ArgumentError, "Invalid #{context} #{name}: #{value} exceeds Excel limit of #{MAX_ROW} rows" if value >= MAX_ROW
      end
      raise ArgumentError, "Invalid #{context} anchor: to_column (#{to_column}) must be >= from_column (#{from_column})" if to_column < from_column
      raise ArgumentError, "Invalid #{context} anchor: to_row (#{to_row}) must be >= from_row (#{from_row})" if to_row < from_row

      { from_column_offset: from_column_offset, from_row_offset: from_row_offset, to_column_offset: to_column_offset, to_row_offset: to_row_offset }.compact.each do |name, value|
        validate_anchor_number!(name, value, context)
      end
    end

    # @api private
    #: (Symbol name, untyped value, String context) -> void
    def self.validate_anchor_number!(name, value, context)
      valid = case value when Integer then !value.negative? end
      raise ArgumentError, "Invalid #{context} #{name}: #{value.inspect} (expected non-negative Integer)" unless valid
    end

    SORT_STATE_FLAGS = %i[column_sort case_sensitive].freeze
    private_constant :SORT_STATE_FLAGS

    # Returns the options of a sort state as a file holds them: without a flag that is
    # off, and with each condition as the keywords of {Elements::SortCondition}, without
    # +descending:+ when it is off.
    #
    # @param options [Hash] Options of sort_state, already checked against SORT_STATE_KEYS.
    # @return [Hash]
    # @raise [ArgumentError] If the conditions are not an Array of Hashes, or one has an unknown key,
    #   or a reference is not a range of a sheet.
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.sort_state_options(options)
      options = options.reject { |key, value| SORT_STATE_FLAGS.include?(key) && !value }
      %i[sort_conditions conditions].each do |key|
        given = with_references(rename_keywords(options[key], SORT_CONDITION_KEYWORDS, "sort_state conditions"), :ref) { |ref| range_ref!(ref, context: "sort_state condition") }
        conditions = Elements::MetadataRecord.parts(Elements::SortCondition, key, given)
        next unless conditions

        options[key] = conditions.map do |condition|
          held = condition.to_h
          warn_criterion_values({ **held, differential_format_id: held[:dxf_id] }, SORT_CONDITION_VALUES, "sort_state conditions")
          # to_h leaves out what is nil, so the only value this drops is a flag that is off.
          held.select { |_name, value| value }
        end
      end
      if options[:ref].nil?
        warn_unwritten_value("sort_state has no ref:, the range that is sorted, and Excel does not open a file without it")
      else
        options[:ref] = range_ref!(options[:ref], context: "sort_state")
      end
      options
    end

    # The values of a filter column of each type and of the parts it holds, each with its type as
    # {Elements::AttributeTypes} takes it, or with the category of {Elements::Enums} it is from.
    criterion_index = Elements::AttributeTypes::UNSIGNED_INT
    criterion_value = %i[text number boolean].freeze
    unsigned_short = (0..65_535)
    FILTER_VALUES = {
      filters: { blank: :boolean, calendar_type: :calendar_type }.freeze,
      custom: { and: :boolean, operator: :filter_operator, val: criterion_value }.freeze,
      dynamic: { dynamic_type: :dynamic_filter_type, val: :number, val_iso: :string, max_val: :number, max_val_iso: :string }.freeze,
      top10: { top: :boolean, percent: :boolean, val: :number, filter_val: :number }.freeze,
      color_filter: { dxf_id: criterion_index, cell_color: :boolean }.freeze,
      icon_filter: { icon_set: :cf_icon_set, icon_id: criterion_index }.freeze
    }.freeze
    # The keywords of the criteria that the other methods take, by the short names of the file format.
    FILTER_KEYWORDS = {
      differential_format_id: :dxf_id, value: :val, value_iso: :val_iso, max_value: :max_val, max_value_iso: :max_val_iso, filter_value: :filter_val
    }.freeze
    # The Hashes of an {Elements::FilterColumn} that hold the criteria of one type.
    FILTER_ATTRIBUTES = { custom_filters: :custom, dynamic_filter: :dynamic, top10: :top10, color_filter: :color_filter }.freeze
    FILTER_BUTTONS = { hidden_button: :boolean, show_button: :boolean }.freeze
    # The Hashes that a filter column holds a list of, by the type and the key.
    FILTER_PARTS = {
      custom: { filters: { operator: :filter_operator, val: criterion_value }.freeze }.freeze,
      filters: {
        date_group_items: {
          date_time_grouping: :date_time_grouping, year: unsigned_short, month: unsigned_short, day: unsigned_short,
          hour: unsigned_short, minute: unsigned_short, second: unsigned_short
        }.freeze
      }.freeze
    }.freeze
    SORT_CONDITION_VALUES = {
      descending: :boolean, sort_by: :sort_by, custom_list: :string, differential_format_id: criterion_index, icon_set: :cf_icon_set, icon_id: criterion_index
    }.freeze
    private_constant :FILTER_KEYWORDS, :FILTER_ATTRIBUTES, :FILTER_VALUES, :FILTER_BUTTONS, :FILTER_PARTS, :SORT_CONDITION_VALUES

    # Returns what filter_column is given as the Hash that a worksheet is written with (see
    # {Elements::FilterColumn.from_spec}), and warns about what of it is not written, or makes a file
    # that breaks the schema.
    #
    # @param filter [Hash, Array, Elements::FilterColumn, Object] The criteria, the values that are shown, or one such value.
    # @param streamed [Boolean] Whether a stream takes them, which wrote a filter without criteria for unknown ones in 0.3.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If the type is unknown, a key of a Hash without a type is, or a list is not one.
    # @api private
    #: (untyped filter, ?streamed: bool) -> Hash[Symbol, untyped]
    def self.filter_criteria(filter, streamed: false)
      spec = case filter
             when Elements::FilterColumn then filter.to_spec
             when Hash then typed_filter(filter_keywords(symbol_keys(filter)), streamed)
             when Array then filter.empty? ? {} : { type: :filters, values: filter }
             else
               warn_value("filter_column", "a Hash of criteria, an Array of values, or one value", filter) if value_form(FILTER_VALUES.fetch(:custom).fetch(:val), filter) || filter.nil?
               { type: :filters, values: [filter.to_s] }
             end
      Elements.frozen_value(checked_filter(spec, spec[:type]))
    end

    # Returns the criteria with the keywords of FILTER_KEYWORDS under the names that a worksheet holds,
    # and warns for these names, unless they are in a part of a filter column that was read.
    #: (Hash[Symbol, untyped] spec) -> Hash[Symbol, untyped]
    def self.filter_keywords(spec)
      type = spec[:type]
      if type.nil?
        return spec.to_h { |key, part| [key, FILTER_ATTRIBUTES.key?(key) ? filter_part_keywords(part, "filter_column #{key}") : part] }
      end

      context = "filter_column type: #{type.to_s.to_sym.inspect}"
      held = filter_part_keywords(spec, context, warn: true)
      held[:filters] = filter_part_keywords(held[:filters], "#{context} filters") if held[:filters].is_a?(Array)
      held
    end

    # Returns a Hash of criteria, or a list of them, as {filter_keywords} does. A part that is frozen is one
    # of a filter column that was read, whose names its caller did not choose.
    #: (untyped part, String context, ?warn: bool) -> untyped
    def self.filter_part_keywords(part, context, warn: !part.frozen?)
      return part.map { |item| filter_part_keywords(item, context) } if part.is_a?(Array)
      return part unless part.is_a?(Hash)

      spec = symbol_keys(part)
      FILTER_KEYWORDS.each { |name, short| warn_deprecated_keyword(short, name, context) if spec.key?(short) } if warn
      spec.transform_keys { |key| (short = FILTER_KEYWORDS[key]) && !spec.key?(short) ? short : key }
    end

    # Returns the name that filter_column takes a keyword of its criteria by, for messages.
    #: (Symbol key) -> Symbol
    def self.filter_keyword_name(key)
      FILTER_KEYWORDS.key(key) || key
    end

    # Returns the criteria with their type as a Symbol. A Hash without a type holds the attributes
    # of a {Elements::FilterColumn}.
    #
    # @raise [ArgumentError] If the type or a key is unknown, and the criteria are not +streamed+.
    #: (Hash[Symbol, untyped] spec, bool streamed) -> Hash[Symbol, untyped]
    def self.typed_filter(spec, streamed)
      given = spec[:type]
      return Elements::FilterColumn.from_spec(0, spec).to_spec if given.nil?

      type = FILTER_VALUES.keys.find { |name| name.name == given.to_s }
      raise ArgumentError, "unknown filter type: #{given.inspect} (expected one of #{Elements::Enums.listed(FILTER_VALUES.keys)})" unless type

      { **spec, type: type }
    rescue ArgumentError => e
      raise unless streamed

      warn_unwritten_value("The criteria of filter_column are not written: #{e.message}")
      {}
    end

    # Returns the criteria that are written, as a worksheet holds them, with the lists as Arrays, and
    # warns about the other ones.
    #
    # @raise [ArgumentError] If a list of Hashes is not one.
    #: (Hash[Symbol, untyped] spec, Symbol? type) -> Hash[Symbol, untyped]
    def self.checked_filter(spec, type)
      return spec if type.nil?

      context = "filter_column type: #{type.inspect}"
      parts = FILTER_PARTS.fetch(type, {}).select { |key, _values| spec[key] }
      held = parts.to_h { |key, values| [key, filter_parts(spec.fetch(key), values, "#{context} #{key}")] }
      held[:values] = filter_values(spec[:values], context) if type == :filters && spec.key?(:values)
      values = { **FILTER_VALUES.fetch(type), **FILTER_BUTTONS }
      # The conditions of a custom filter are given as a list, or as the one condition itself.
      values = values.except(:operator, :val) if held.key?(:filters)
      single = spec.except(:type, *held.keys).compact
      single.except(*values.keys).each_key { |key| warn_unwritten_keyword(filter_keyword_name(key), (":values" if type == :filters && key == :filters), context) }
      warn_criterion_values(single, values, context)
      Elements::FilterColumn.from_spec(0, { type: type, **single.slice(*values.keys), **held }).to_spec
    end

    # Returns the values that a filter shows as an Array, and warns if one of them is neither a text,
    # a number, nor true or false.
    #: (untyped values, String context) -> Array[untyped]
    def self.filter_values(values, context)
      list = values.is_a?(Enumerable) && !values.is_a?(Hash) ? values.to_a : [*values]
      warn_value("#{context} values", "an Array of texts and numbers", values) unless list.all? { |value| Elements::AttributeTypes.match?(%i[text number boolean], value) }
      list
    end

    # Returns the Hashes that a filter holds a list of with Symbol keys, and warns about what they
    # hold that is not written as a file has it.
    #
    # @raise [ArgumentError] If +parts+ is not an Array of Hashes.
    #: (untyped parts, Hash[Symbol, untyped] values, String context) -> Array[Hash[Symbol, untyped]]
    def self.filter_parts(parts, values, context)
      form = "an Array of Hashes of #{values.keys.map { |key| "#{filter_keyword_name(key)}:" }.join(", ")}"
      reject_value(context, form, parts) unless parts.is_a?(Array) && parts.all?(Hash)
      warn_value(context, "one or two conditions", parts) if values.key?(:operator) && !parts.size.between?(1, 2)
      parts.map do |part|
        held = symbol_keys(part)
        held.except(*values.keys).each_key { |key| warn_unwritten_keyword(key, nil, context) }
        warn_criterion_values(held, values, context)
        held
      end
    end

    # Warns about each value of a filter or a sort condition that is not of its type.
    #: (Hash[Symbol, untyped] held, Hash[Symbol, untyped] values, String context) -> void
    def self.warn_criterion_values(held, values, context)
      values.each do |key, type|
        value = held[key]
        form = type.is_a?(Symbol) && Elements::Enums.category?(type) ? Elements::Enums.form(type, value) : value_form(type, value)
        warn_value("#{context} #{filter_keyword_name(key)}", form, value) if form
      end
    end
    private_class_method :filter_keywords, :filter_part_keywords, :filter_keyword_name, :typed_filter, :checked_filter, :filter_values, :filter_parts, :warn_criterion_values

    # Notes in +letters+ the letter that the filter column with an index is given by, if it is given by one.
    #
    # @api private
    #: (Hash[Integer, String] letters, Integer index, Integer | String | Symbol column) -> void
    def self.hold_filter_letter(letters, index, column)
      letters.delete(index)
      letters[index] = column.to_s.upcase if column.to_s.match?(/\A[A-Za-z]/)
    end

    # Warns about the filter columns of a sheet that filter nothing: the ones of a sheet without an
    # auto_filter, which are not written, and the ones beside its range. A column given by its
    # letter is counted from the first column of the range until 0.4.0, and is warned about
    # if the range does not start in column A.
    #
    # @param columns [Hash{Integer => Object}] The criteria by the index of their column in the range.
    # @param letters [Hash{Integer => String}] The letters that the columns were given by.
    # @param range [String, nil] The auto_filter.
    # @return [void]
    # @api private
    #: (Hash[Integer, untyped] columns, Hash[Integer, String] letters, String? range) -> void
    def self.warn_filter_columns(columns, letters, range)
      return if columns.empty?
      return warn_unwritten_value("filter_column is given on a sheet without an auto_filter, and is not written") if range.nil?

      _top, left, _bottom, right = parse_merge_bounds(range) || return
      columns.each_key do |index|
        letter = letters[index]
        if letter && left.positive?
          warn_moved_filter_column(index, letter, left, range)
        elsif index > right - left
          warn_unwritten_value("filter_column #{index} filters nothing; the auto_filter on #{range} has #{right - left + 1} columns, counted from 0")
        end
      end
    end

    # Warns that a filter column given by a letter is another column from 0.4.0.
    #: (Integer index, String letter, Integer left, String range) -> void
    def self.warn_moved_filter_column(index, letter, left, range)
      column = Elements::Cell._column_letter(left + index)
      Deprecation.warn("filter_column #{letter.inspect} filters column #{column}, counted from the first column of the auto_filter on #{range}. " \
                       "It will filter column #{letter} in version 0.4.0; use #{index} to filter column #{column}#{", or #{index - left} for column #{letter}" if index >= left}.", uplevel: nil)
    end
    private_class_method :warn_moved_filter_column

    # Returns the sort state that a call of sort_state gives, or nil if the call gives nothing and
    # so reads the sort state.
    #
    # @param ref [String, Symbol, nil] The first argument.
    # @param sort_conditions [Array<Hash>, nil] The second argument.
    # @param opts [Hash] The keywords.
    # @return [Hash{Symbol => Object}, nil]
    # @raise [ArgumentError] If a keyword, a reference, or a sort method is invalid.
    # @api private
    #: (untyped ref, untyped sort_conditions, Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]?
    def self.given_sort_state(ref, sort_conditions, opts)
      opts = validate_enum_fields!(sort_state_keywords(opts).compact, { sort_method: :sort_method })
      return if [ref, sort_conditions, *opts.values].none?

      warn_unwritten_value("sort_state is given the range #{ref} and ref: #{opts.fetch(:ref)}") if ref && opts[:ref] && opts[:ref] != ref
      sort_state_options({ ref: ref, sort_conditions: sort_conditions }.compact.merge(opts))
    end

    # The keywords of +image+ that 0.4.0 rejects, each with what replaces it, as {rename_keywords}
    # takes them.
    IMAGE_KEYWORDS = {
      deprecated: {
        line_color: "line: { color: }", line_width: "line: { width: } in points",
        src_rect: "source_rect: in percent", alpha_mod_fix: "alpha_modulation: in percent"
      }.freeze
    }.freeze
    # The keyword of an image that takes the place of each keyword an image holds.
    IMAGE_KEYWORD_PAIRS = { line_color: :line, line_width: :line, src_rect: :source_rect, alpha_mod_fix: :alpha_modulation }.freeze
    # The keys of what {drawing_line} returns that the line of an image can hold.
    IMAGE_LINE_KEYS = %i[color width width_points].freeze
    private_constant :IMAGE_KEYWORDS, :IMAGE_KEYWORD_PAIRS, :IMAGE_LINE_KEYS

    # Returns the keywords of +image+ as an image holds them, and warns for each keyword that
    # 0.4.0 rejects. +line:+, +source_rect:+, and +alpha_modulation:+ are converted as
    # {held_image_keywords} describes, and a rectangle without a side is no rectangle.
    #
    # @param opts [Hash] The keywords of +image+ other than the ones of its signature.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.image_keywords(opts)
      opts = validate_allowed_keywords(opts, allowed: IMAGE_KEYS, context: "image", aliases: { ext: :extension }, changes: IMAGE_KEYWORDS)
      validate_enum_fields!(opts, { edit_as: :edit_as })
      opts[:line_color] = normalize_drawing_color!(opts.fetch(:line_color), context: "image line_color") if opts.key?(:line_color)
      held = check_option_types(:image, held_image_keywords(opts, "image"))
      held[:src_rect] = image_source_rect(held.fetch(:src_rect)) if held.key?(:src_rect)
      held
    end

    # Returns +opts+ with the keywords of an image that 0.4.0 adds stored as an image holds them
    # today: +line:+ (<tt>{ color:, width: }</tt>, the width in points) as +line_color+ and
    # +line_width+ in EMU, +source_rect:+ (sides in percent, -100 to 100) as +src_rect+ in
    # thousandths of a percent, and +alpha_modulation:+ (percent, 0 to 100) as +alpha_mod_fix+ in
    # thousandths of a percent. The other keys are returned as they are.
    #
    # @param opts [Hash{Symbol => Object}] Keywords of an image.
    # @param context [String] What takes the keywords, for the message of a keyword given twice.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is given together with the one it replaces, or a value
    #   is not what its keyword takes.
    # @api private
    #: (Hash[Symbol, untyped] opts, String context) -> Hash[Symbol, untyped]
    def self.held_image_keywords(opts, context)
      IMAGE_KEYWORD_PAIRS.each do |held, replacement|
        raise ArgumentError, "#{context} takes #{replacement.inspect} or #{held.inspect}, not both" if opts.key?(replacement) && opts.key?(held)
      end
      held = opts.except(:line, :source_rect, :alpha_modulation)
      line = opts[:line]
      held.update(image_line(line)) unless line.nil?
      rect = opts[:source_rect]
      rect = rect.to_h if rect.instance_of?(Elements::SourceRect)
      held[:src_rect] = drawing_rect(rect, SIGNED_FIXED_PERCENT, [:source_rect], "image") unless rect.nil?
      alpha = opts[:alpha_modulation]
      held[:alpha_mod_fix] = drawing_number(alpha, FIXED_PERCENT, [:alpha_modulation], "image") unless alpha.nil?
      held
    end

    # Returns the +line:+ of an image as an image holds it: +line_color+ and +line_width+.
    #
    # @param value [Hash, Elements::DrawingLine] The value of the keyword.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If {drawing_line} rejects +value+, or it has a key that the line of
    #   an image cannot hold yet.
    # @api private
    #: (untyped value) -> Hash[Symbol, untyped]
    def self.image_line(value)
      line = drawing_line(value, [:line], "image")
      unavailable = (line.keys - IMAGE_LINE_KEYS).first
      raise ArgumentError, "#{drawing_label([:line, unavailable], "image")} is not available for an image yet; its line takes color: and width:" if unavailable

      held = {} #: Hash[Symbol, untyped]
      held[:line_color] = held_drawing_color(line.fetch(:color), %i[line color], "image") if line.key?(:color)
      held[:line_width] = line.fetch(:width) if line.key?(:width)
      held
    end

    # Returns the +src_rect:+ of an image as a file holds it: an {Elements::SourceRect}, or
    # nil for a rectangle without a side, which is read back as no rectangle.
    #
    # @param value [Elements::SourceRect, Hash, nil]
    # @return [Elements::SourceRect, nil]
    # @raise [ArgumentError] If +value+ is of another kind, or a Hash has an unknown key.
    #: (untyped value) -> Elements::SourceRect?
    def self.image_source_rect(value)
      rect = Elements::MetadataRecord.part(Elements::SourceRect, :src_rect, value)
      rect unless rect.nil? || rect.empty?
    end

    # Validates sort_state range and condition references.
    #
    # @api private
    #: (untyped ref, untyped conditions) -> void
    def self.validate_sort_state_refs!(ref, conditions)
      validate_cell_range!(ref, context: "sort_state") unless ref.nil?
      each_reference(conditions, :ref) { |condition_ref| validate_cell_range!(condition_ref, context: "sort_state condition") }
    end

    # Yields the reference that each Hash or value object in +entries+ has under +name+.
    #
    # @api private
    #: (untyped entries, Symbol name) { (untyped) -> void } -> void
    def self.each_reference(entries, name)
      case entries
      when Array
        entries.each do |entry|
          reference = case entry
                      when Hash then entry[name]
                      else entry.public_send(name) if entry.respond_to?(name)
                      end
          yield reference unless reference.nil?
        end
      end
    end

    # Returns +entries+ with the reference that each Hash or value object in them has under +name+
    # replaced by what the block returns for it.
    #
    # @api private
    #: (untyped entries, Symbol name) { (untyped) -> untyped } -> untyped
    def self.with_references(entries, name)
      return entries unless entries.is_a?(Array)

      entries.map do |entry|
        case entry
        when Hash then entry[name].nil? ? entry : entry.merge(name => yield(entry[name]))
        else entry.respond_to?(name) && !entry.public_send(name).nil? ? entry.with(name => yield(entry.public_send(name))) : entry
        end
      end
    end

    # The names of the parts of a sparkline that 0.4.0 rejects, and the ones that replace them.
    SPARKLINE_KEYWORDS = { data_ref: :formula, f: :formula, data: :formula, location_ref: :sqref, location: :sqref }.freeze
    # The parts of a sparkline, and what is close to them.
    SPARKLINE_PARTS = Ractor.make_shareable({ sqref: %i[cell ref], formula: %i[range source values] })
    private_constant :SPARKLINE_KEYWORDS, :SPARKLINE_PARTS

    # Returns the +sparklines:+ of a sparkline group with the parts of each under the names of
    # {Elements::Sparkline} and the cell as a file holds it. An entry that is a String or a Symbol is
    # the cell itself. Such an entry, and a cell given under a name that 0.4.0 rejects, can be no reference.
    #
    # @raise [ArgumentError] If the +sqref:+ of a sparkline is not a reference.
    # @api private
    #: (untyped sparklines) -> untyped
    def self.sparkline_entries(sparklines)
      return if sparklines.nil?

      kinds = [Hash, String, Symbol, Elements::Sparkline]
      reject_value("sparkline_group sparklines", "an Array of Hashes of formula: and sqref:", sparklines) unless sparklines.is_a?(Array) && sparklines.all? { |entry| kinds.any? { |kind| entry.is_a?(kind) } }

      sparklines.map do |entry|
        case entry
        when String, Symbol then { sqref: canonical_range(entry) || entry.to_s }
        when Hash then sparkline_parts(symbol_keys(entry))
        else with_references([entry], :sqref) { |sqref| sqref!(sqref, context: "sparkline_group") }.first
        end
      end
    end

    # Returns the cell and the data range of a sparkline, and warns for the other keywords.
    #
    # @raise [ArgumentError] If +sqref:+ is not a reference.
    # @api private
    #: (Hash[Symbol, untyped] entry) -> Hash[Symbol, untyped]
    def self.sparkline_parts(entry)
      (entry.keys - SPARKLINE_PARTS.keys).each do |key|
        if (name = SPARKLINE_KEYWORDS[key])
          warn_deprecated_keyword(key, name, "a sparkline")
        else
          warn_unwritten_keyword(key, SPARKLINE_PARTS.keys.find { |part| SPARKLINE_PARTS.fetch(part).include?(key) }&.inspect, "a sparkline")
        end
      end
      formula, cell = %i[formula sqref].map { |part| [part, *SPARKLINE_KEYWORDS.keys.select { |key| SPARKLINE_KEYWORDS[key] == part }].filter_map { |key| entry[key] }.first }
      warn_value("a sparkline formula", "the range of the data, such as \"Sheet1!A1:E1\"", formula) unless [NilClass, String, Symbol].any? { |kind| formula.is_a?(kind) }
      cell = entry[:sqref] ? sqref!(cell, context: "sparkline_group") : canonical_range(cell) || cell&.to_s
      { sqref: cell, formula: (formula_string(formula) unless formula.nil?) }.compact
    end

    # Returns the active cell and the selected ranges that selection is given. Without +sqref+,
    # +active_cell+ is what is selected, and its first cell is the active one.
    #
    # @raise [ArgumentError] If one of them is not a reference.
    # @api private
    #: (untyped active_cell, untyped sqref) -> [String?, String?]
    def self.selection_refs(active_cell, sqref)
      return [(cell_ref!(active_cell, context: "selection active_cell") unless active_cell.nil?), sqref!(sqref, context: "selection")] unless sqref.nil?
      return [nil, nil] if active_cell.nil?

      selected = sqref!(active_cell, context: "selection")
      [selected[/\A[A-Z]+\d+/], selected]
    end

    # Validates sparkline location references inside a sparkline_group sparklines array.
    #
    # @api private
    #: (untyped sparklines) -> void
    def self.validate_sparkline_refs!(sparklines)
      each_reference(sparklines, :sqref) { |sqref| validate_sqref!(sqref, context: "sparkline_group") }
    end

    # Parses a merge range string into 0-based [r1, c1, r2, c2] bounds, or nil if invalid or inverted.
    #
    # @param range [Object] Cell or range reference (e.g. "A1:B2").
    # @return [Array(Integer, Integer, Integer, Integer), nil]
    #: (untyped range) -> [Integer, Integer, Integer, Integer]?
    def self.parse_merge_bounds(range)
      bounds = range_corners(range)&.flatten #: untyped
      top, left, bottom, right = bounds
      bounds if bounds && top <= bottom && left <= right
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

    # The settings of a sheet or a workbook that were given so far, for the settings it has one of
    # (ADR 0050). The method of such a setting gives it, and its assignment replaces it.
    #
    # @api private
    class Settings
      #: () -> void
      def initialize
        @given = {} #: Hash[Symbol, bool]
      end

      # Records that the method of a setting gave it, and warns if it was given before.
      #: (Symbol name) -> void
      def called(name)
        if @given[name]
          Deprecation.warn("#{name} for a setting that is already given is deprecated; give every option in one call, " \
                           "or replace the setting with #{name} = { ... }. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
        end
        @given[name] = true
      end

      # Records that a setting was assigned. nil and an empty value clear it.
      #: (Symbol name, untyped value) -> void
      def assigned(name, value)
        @given[name] = value && !(value.respond_to?(:empty?) && value.empty?) ? true : false
      end

      # Warns if an assignment that adds to the options +held+ of a setting keeps one that +options+
      # does not give, and lets the method of the setting add them.
      #: (Symbol name, Hash[Symbol, untyped]? held, Hash[Symbol, untyped] options) -> void
      def merged(name, held, options)
        kept = (held || Elements::EMPTY_HASH).compact.keys.select { |key| options[key].nil? }
        unless kept.empty?
          Deprecation.warn("#{name}= without #{kept.map { |key| "#{key}:" }.join(", ")}, which was given before, is deprecated; " \
                           "give every option. It will replace the whole setting in version 0.4.0.", uplevel: nil)
        end
        @given[name] = false
      end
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

      # Overlap check shared by the indexed rectangles and the nodes that cover them.
      #
      # @api private
      module Bounds # :nodoc:
        attr_reader :min_row #: Integer
        attr_reader :min_col #: Integer
        attr_reader :max_row #: Integer
        attr_reader :max_col #: Integer

        #: (Bounds other) -> bool
        def overlaps?(other)
          @min_row <= other.max_row && @max_row >= other.min_row && @min_col <= other.max_col && @max_col >= other.min_col
        end
      end

      # An indexed range.
      #
      # @api private
      class Rectangle # :nodoc:
        include Bounds

        attr_reader :range #: String?

        #: (Integer min_row, Integer min_col, Integer max_row, Integer max_col, String? range) -> void
        def initialize(min_row, min_col, max_row, max_col, range)
          @min_row = min_row
          @min_col = min_col
          @max_row = max_row
          @max_col = max_col
          @range = range
        end
      end

      # A tree node. The entries of a leaf are {Rectangle}s and those of other nodes are Nodes.
      #
      # @api private
      class Node # :nodoc:
        include Bounds

        attr_reader :leaf #: bool
        attr_reader :entries #: Array[untyped]

        #: (bool leaf, Array[untyped] entries) -> void
        def initialize(leaf, entries)
          @leaf = leaf
          self.entries = entries
        end

        # Replaces the entries and shrinks the bounds to them.
        #: (Array[untyped] entries) -> void
        def entries=(entries)
          @entries = entries
          @min_row = MAX_ROW
          @min_col = MAX_COLUMN
          @max_row = -1
          @max_col = -1
          entries.each { |entry| cover(entry) }
        end

        # Extends the bounds to cover +other+. Here and in {#enlargement}, Array#max would
        # allocate an Array per call when a library extends that method.
        #: (Bounds other) -> void
        def cover(other)
          @min_row = other.min_row if other.min_row < @min_row
          @min_col = other.min_col if other.min_col < @min_col
          @max_row = other.max_row if other.max_row > @max_row
          @max_col = other.max_col if other.max_col > @max_col
        end

        #: () -> Integer
        def area
          (@max_row - @min_row + 1) * (@max_col - @min_col + 1)
        end

        # Returns how many cells the bounds would gain by covering +other+.
        #: (Bounds other) -> Integer
        def enlargement(other)
          # rubocop:disable Style/MinMaxComparison
          top = other.min_row < @min_row ? other.min_row : @min_row
          left = other.min_col < @min_col ? other.min_col : @min_col
          bottom = other.max_row > @max_row ? other.max_row : @max_row
          right = other.max_col > @max_col ? other.max_col : @max_col
          # rubocop:enable Style/MinMaxComparison
          ((bottom - top + 1) * (right - left + 1)) - area
        end
      end
      private_constant :Bounds, :Rectangle, :Node

      #: () -> void
      def initialize
        @root = Node.new(true, []) #: Node
      end

      # Returns the first overlapping range string, or nil if +bounds+ is disjoint.
      #
      # @param bounds [Array(Integer, Integer, Integer, Integer)]
      # @return [String, nil]
      #: ([Integer, Integer, Integer, Integer] bounds) -> String?
      def find_overlap(bounds)
        find_overlapping(@root, Rectangle.new(*bounds, nil))&.range
      end

      # Inserts a disjoint rectangle into the R-tree index.
      #
      # @param range [String]
      # @param bounds [Array(Integer, Integer, Integer, Integer)]
      # @return [void]
      #: (String range, [Integer, Integer, Integer, Integer] bounds) -> void
      def add(range, bounds)
        insert(Rectangle.new(*bounds, range))
      end

      # Raises ArgumentError if +range+ overlaps an indexed range, otherwise adds and returns +range+.
      #
      # @param range [String]
      # @param bounds [Array(Integer, Integer, Integer, Integer), nil]
      # @return [String]
      #: (String range, ?[Integer, Integer, Integer, Integer]? bounds) -> String
      def check_and_add!(range, bounds = DslHelpers.parse_merge_bounds(range))
        return range unless bounds

        rectangle = Rectangle.new(*bounds, range)
        overlapping = find_overlapping(@root, rectangle)
        raise ArgumentError, "Overlapping merged cell ranges: #{overlapping.range} and #{range}" if overlapping

        insert(rectangle)
        range
      end

      private

      # Returns an indexed rectangle under +node+ that overlaps +rectangle+, or nil.
      #: (Node node, Rectangle rectangle) -> Rectangle?
      def find_overlapping(node, rectangle)
        node.entries.each do |entry|
          next unless entry.overlaps?(rectangle)

          found = node.leaf ? entry : find_overlapping(entry, rectangle)
          return found if found
        end
        nil
      end

      #: (Rectangle rectangle) -> void
      def insert(rectangle)
        path = [@root] #: Array[Node]
        path << choose_child(path.last, rectangle) until path.last.leaf
        added = rectangle #: untyped
        path.reverse_each do |node|
          node.cover(rectangle)
          node.entries << added if added
          added = (split!(node) if node.entries.size > MAX_ENTRIES)
        end
        @root = Node.new(false, [@root, added]) if added
      end

      # Returns the child that grows least by covering +rectangle+, and the smallest of those that grow equally.
      #: (Node node, Rectangle rectangle) -> Node
      def choose_child(node, rectangle)
        node.entries.min_by { |child| (child.enlargement(rectangle) * MAX_ROW * MAX_COLUMN) + child.area }
      end

      # Moves part of the entries of +node+ to a new node and returns it. Divides the entries by
      # row or by column, whichever gives nodes that cover fewer cells.
      #: (Node node) -> Node
      def split!(node)
        by_row = node.entries.sort_by(&:min_row)
        by_col = node.entries.sort_by(&:min_col)
        halves = [by_row, by_col].map { |sorted| [sorted.first(MIN_ENTRIES), sorted.drop(MIN_ENTRIES)].map { |entries| Node.new(node.leaf, entries) } } #: Array[untyped]
        kept, sibling = halves.min_by { |nodes| nodes.sum(&:area) }
        node.entries = kept.entries
        sibling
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

    # The most UTF-16 code units Excel accepts in a table name or a defined name.
    MAX_NAME_LENGTH = 255
    # The ASCII characters Excel accepts in a table name or a defined name are letters, digits,
    # "_", ".", "\" and "?". It accepts the characters outside ASCII.
    NAME_FORBIDDEN_CHARACTER = /[\x00-\x7F&&[^A-Za-z0-9_.\\?]]/
    # Excel reads these as the logical values and as the row, the column, and the cell of an R1C1 reference.
    RESERVED_NAMES = %w[true false r c rc].freeze
    # "R", "C" or "RC" followed by a number starts an R1C1 reference when the number is a row (after "R")
    # or a column (after "C") of a sheet. Excel does not read a number that a "." follows as one.
    R1C1_REFERENCE_START = /\A(?:(?<row>R)|R?C)(?<number>\d+)(?![\d.])/i
    private_constant :MAX_NAME_LENGTH, :NAME_FORBIDDEN_CHARACTER, :RESERVED_NAMES, :R1C1_REFERENCE_START

    # Validates a table name or display name as Excel does when it opens a workbook: the checks of
    # {validate_defined_name!}, and the name must not be an A1 cell reference inside a sheet.
    #
    # @param name [Object]
    # @param context [String]
    # @return [String]
    # @raise [ArgumentError]
    # @api private
    #: (untyped name, ?context: String) -> String
    def self.validate_table_name!(name, context: "table name")
      validate_name_syntax!(name, context)
      raise ArgumentError, "#{context} #{name.inspect} must not resemble a cell reference" if cell_coordinates(name)

      name
    end

    # Validates a defined name as Excel does when it opens a workbook. The name is a non-empty
    # String of at most 255 UTF-16 code units. It starts with a letter, "_" or "\", and holds no
    # whitespace and no ASCII character other than letters, digits, "_", ".", "\" and "?". It is
    # not "true", "false", "R", "C" or "RC" in any letter case, and does not start with "R" and the
    # number of a row, or "C" or "RC" and the number of a column, as "R2D2" does, unless a "." follows
    # the number. Excel opens a workbook whose defined name is an A1 cell reference such as "A1" or
    # "R1", so those are allowed.
    #
    # @param name [Object]
    # @return [String]
    # @raise [ArgumentError]
    # @api private
    #: (untyped name) -> String
    def self.validate_defined_name!(name)
      validate_name_syntax!(name, "defined name")
    end

    # Raises ArgumentError unless +name+ follows the rules that table names and defined names share.
    #
    # @api private
    #: (untyped name, String context) -> String
    def self.validate_name_syntax!(name, context)
      raise ArgumentError, "#{context} must be a non-empty String (got #{name.inspect})" unless name.is_a?(String) && !name.empty?
      raise ArgumentError, "#{context} #{name.inspect} must not start with a digit" if name.match?(/\A\d/)
      raise ArgumentError, "#{context} #{name.inspect} must not contain whitespace" if name.match?(/\s/)
      raise ArgumentError, "#{context} #{name.inspect} must not start with #{name[0].inspect}" if name.start_with?(".", "?")

      forbidden = name[NAME_FORBIDDEN_CHARACTER]
      raise ArgumentError, "#{context} #{name.inspect} must not contain #{forbidden.inspect}" if forbidden

      length = Ooxml::Utils.utf16_length(name)
      raise ArgumentError, "#{context} must be at most #{MAX_NAME_LENGTH} characters, counted in UTF-16 code units (got #{length})" if length > MAX_NAME_LENGTH
      raise ArgumentError, "#{context} #{name.inspect} is reserved by Excel" if RESERVED_NAMES.include?(name.downcase)

      reference = r1c1_reference_start(name)
      raise ArgumentError, "#{context} #{name.inspect} must not start with #{reference.inspect}, which Excel reads as a row or a column" if reference && !cell_coordinates(name)

      name
    end
    private_class_method :validate_name_syntax!

    # Returns the start of +name+ that Excel reads as the row or the column of an R1C1 reference:
    # "R" and a row number, or "C" or "RC" and a column number, inside the bounds of a sheet and
    # with no "." after it.
    #
    # @api private
    #: (String name) -> String?
    def self.r1c1_reference_start(name)
      match = R1C1_REFERENCE_START.match(name) or return nil
      match.to_s if match[:number].to_i.between?(1, match[:row] ? MAX_ROW : MAX_COLUMN)
    end
    private_class_method :r1c1_reference_start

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
      expanded = decompose_canonically(Ooxml::Utils.utf8_text(name).gsub(IGNORED_CHARACTERS, ""))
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

    # Returns what tells a defined name from others in Excel, its name and its scope without letter case.
    #
    # @param name [String]
    # @param local_sheet [String, nil] Local scope sheet name, or nil for workbook scope.
    # @param taken [Hash] What this method returned for the defined names there are, each mapped to true.
    # @return [Array(String, String), Array(String, nil)]
    # @raise [ArgumentError] If +taken+ has it.
    #: (untyped name, String? local_sheet, Hash[[String, String?], bool] taken) -> [String, String?]
    def self.defined_name_key!(name, local_sheet, taken)
      key = [excel_name_key(name.to_s), local_sheet && excel_name_key(local_sheet)] #: [String, String?]
      raise ArgumentError, "Duplicate defined name #{name.inspect}#{" in scope #{local_sheet.inspect}" if local_sheet}" if taken.key?(key)

      key
    end

    # Takes the defined name +name+ of a sheet out of +names+, and what {defined_name_key!} returned for it out of +taken+.
    #
    # @api private
    #: (Array[untyped] names, Hash[[String, String?], bool] taken, String name, String sheet) -> void
    def self.remove_defined_name(names, taken, name, sheet)
      names.reject! { |entry| entry[:name] == name && entry[:local_sheet_name] == sheet }
      taken.delete(defined_name_key!(name, sheet, {}))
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

    # Returns the groups of custom property names that Excel takes for one name. Excel compares
    # them without regard to letter case, and keeps width, kana type, accents, and ß against SS
    # distinct. It does not open a workbook in which two properties have names it takes for one.
    #
    # @param names [Array<String>]
    # @return [Array<Array<String>>] The distinct names of each group, in the order given.
    # @api private
    #: (Array[String] names) -> Array[Array[String]]
    def self.custom_property_name_clashes(names)
      names.uniq.group_by(&:downcase).values.select { |group| group.size > 1 }
    end

    # Raises ArgumentError if +name+ differs only by letter case from one of +names+.
    #
    # @param name [String]
    # @param names [Hash{String => String}] The names of the custom properties given so far, by their lowercase form.
    # @return [void]
    # @raise [ArgumentError]
    # @api private
    #: (String name, Hash[String, String] names) -> void
    def self.check_custom_property_name!(name, names)
      other = names[name.downcase]
      raise ArgumentError, "custom property name #{name.inspect} differs from #{other.inspect} only by letter case" if other && other != name
    end

    # Normalizes merge cell range string into a canonical range reference (e.g. "A1:C3").
    #
    # @param range [String]
    # @param strict_excel_mode [Boolean]
    # @return [String]
    #: (String | Symbol range, ?strict_excel_mode: bool) -> String
    def self.normalize_merge_range(range, strict_excel_mode: true)
      str = canonical_range(range) || range.to_s
      raise ArgumentError, "Invalid merge range format: '#{range}'. Expected format like 'A1:B2'." if strict_excel_mode && !parse_merge_bounds(str)

      str
    end

    LEGACY_PASSWORD_HASH_PATTERN = /\A[0-9A-Fa-f]{4}\z/

    # Validates a legacy 16-bit XOR password hash string (4 hex digits per ECMA-376 / ADR 0031).
    #
    # @api private
    #: (Symbol key, untyped value) -> void
    def self.validate_legacy_password_hash!(key, value)
      return if value.nil? || (value.is_a?(String) && value.match?(LEGACY_PASSWORD_HASH_PATTERN))

      raise ArgumentError, "#{key} must be a 4-character hexadecimal string"
    end

    PREHASHED_PASSWORD_KEYS = %i[legacy_password_hash algorithm_name hash_value salt_value spin_count].freeze
    private_constant :PREHASHED_PASSWORD_KEYS

    # Returns +opts+ with Symbol keys and with +password+ replaced by its SHA-512 fields.
    #
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.hash_password_option(opts)
      normalized = symbol_keys(opts)
      password = normalized.delete(:password)
      %i[legacy_password_hash legacy_revisions_password_hash].each { |key| validate_legacy_password_hash!(key, normalized[key]) }
      return normalized if password.nil?
      raise ArgumentError, "password must be a non-empty String" unless password.is_a?(String) && !password.empty?
      raise ArgumentError, "cannot combine password with legacy_password_hash or pre-hashed SHA-512 fields" if normalized.values_at(*PREHASHED_PASSWORD_KEYS).any?

      normalized.merge(Ooxml::Utils.hash_password(password))
    end

    # Returns the +value+ of a protection of a sheet, a range, or a workbook that a loaded object is given.
    # A Hash with a +password:+ holds the hash of it, and protects what the password is for.
    #
    # @api private
    #: (untyped klass, untyped value) -> untyped
    def self.hashed_protection(klass, value)
      return value if !value.is_a?(Hash) || symbol_keys(value)[:password].nil? || symbol_keys(value).values_at(*PREHASHED_PASSWORD_KEYS).any?

      if klass == Elements::SheetProtection then { sheet: true, **hash_password_option(value) }
      elsif klass == Elements::WorkbookProtection then normalize_workbook_protection(value)
      elsif klass == Elements::ProtectedRange then hash_password_option(value)
      else value
      end
    end

    # Normalizes protection options and unconditionally hashes a plain-text +password+ with SHA-512.
    # Legacy 16-bit XOR hashes must be passed explicitly via +legacy_password_hash+.
    #
    # @param opts [Hash]
    # @param element_class [Class, nil] Optional metadata record class for strict keyword validation.
    # @return [Hash]
    #: (Hash[untyped, untyped] opts, ?element_class: Class?) -> Hash[Symbol, untyped]
    def self.normalize_protection_options(opts, element_class: nil)
      normalized = hash_password_option(opts)
      return normalized unless element_class

      normalized = { sheet: true, **normalized.compact } if element_class == Elements::SheetProtection
      method = element_class == Elements::SheetProtection ? :sheet_protection : :protected_range
      check_option_types(method, Elements::StrictKeywords.normalize(element_class, normalized))
    end

    # Normalizes workbook protection options. A plain-text +password+ is unconditionally hashed into
    # algorithm_name, hash_value, salt_value, and spin_count. Legacy 16-bit XOR hashes must be passed
    # explicitly via +legacy_password_hash+ / +legacy_revisions_password_hash+.
    #
    # @param opts [Hash]
    # @return [Hash]
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_workbook_protection(opts)
      hashed = hash_password_option(opts)
      # Without a lock Excel asks for no password. The structure is what its dialog locks.
      hashed = { **hashed, lock_structure: true } if symbol_keys(opts)[:password] && hashed.values_at(:lock_structure, :lock_windows, :lock_revision).all?(&:nil?)
      held = check_option_types(:workbook_protection, Elements::StrictKeywords.normalize(Elements::WorkbookProtection, hashed))
      ["", "revisions_"].each do |prefix|
        next if held[:"#{prefix}algorithm_name"]

        %w[hash_value salt_value spin_count].each do |name|
          key = :"#{prefix}#{name}"
          warn_unwritten_value("workbook_protection #{key}: is not written without #{prefix}algorithm_name:") if held[key]
        end
      end
      held
    end

    # Normalizes column index or letter or Range to an array of 0-based column integers.
    #
    # @param index [Integer, String, Symbol, Range, Array]
    # @return [Array<Integer>]
    #: (untyped index) -> Array[Integer]
    def self.normalize_column_indices(index)
      case index
      when Range
        run = column_run(index)
        warn_unwritten_value("The range #{index.inspect} of columns is empty, and nothing is written for it") if run.none?
        run.to_a
      when Array then index.flat_map { |entry| normalize_column_indices(entry) }
      else
        [Elements::Cell._column_index(index)]
      end
    end

    # Returns the columns of a Range given by indexes or letters as a Range of 0-based indexes. One
    # without a beginning starts at the first column, and one without an end stops at the last one of a sheet.
    #
    # @raise [ArgumentError] If an end is no column.
    # @api private
    #: (untyped range) -> Range[Integer]
    def self.column_run(range)
      index_range(range, MAX_COLUMN) { |column| Elements::Cell._column_index(column) }
    end

    # Returns the rows of a Range of 0-based indexes, as {column_run} does the columns.
    #
    # @param range [Range]
    # @param context [String] What takes the rows.
    # @raise [ArgumentError] If an end is not the index of a row.
    # @api private
    #: (untyped range, String context) -> Range[Integer]
    def self.row_run(range, context)
      index_range(range, MAX_ROW) do |row|
        reject_value(context, "the 0-based index of a row, or a Range of them", range) unless Elements::AttributeTypes.match?(0..MAX_ROW, row)
        row
      end
    end

    # @api private
    #: (untyped range, Integer limit) { (untyped) -> Integer } -> Range[Integer]
    def self.index_range(range, limit)
      first = range.begin.nil? ? 0 : yield(range.begin)
      open = range.end.nil? || (range.end.is_a?(Float) && range.end.infinite?)
      last = open ? limit - 1 : yield(range.end)
      last -= 1 if range.exclude_end? && !open
      raise ArgumentError, "#{limit == MAX_ROW ? "Row index #{last} is out of range: rows" : "Column index #{last} is out of range: columns"} are 0-based and must be between 0 and #{limit - 1}" if last >= limit

      first..last
    end

    # Returns +rows+ of a rule, the 0-based index of a row, a Range of them, or an Array of both, with
    # the ends of each Range, and warns for what is neither.
    #
    # @api private
    #: (untyped rows, String context) -> Array[Integer | Range[Integer]]
    def self.row_runs(rows, context)
      entries = case rows when Array then rows else [rows].compact end
      others = entries.reject { |row| row.is_a?(Range) || row.is_a?(Integer) }
      others.each { |row| warn_unwritten_value("#{context} takes the 0-based index of a row, a Range of them, or an Array of both, and #{row.inspect} is left out") }
      (entries - others).map { |row| row.is_a?(Range) ? row_run(row, context) : row }
    end

    # Returns the index of the row that group_rows is given, and warns for what is no Integer.
    #
    # @raise [ArgumentError] If it is no number.
    # @api private
    #: (untyped row) -> Integer
    def self.grouped_row(row)
      return row if row.is_a?(Integer)

      form = "the 0-based index of a row, a Range of them, or an Array of both"
      reject_value("group_rows rows", form, row) unless row.respond_to?(:to_i)
      warn_value("group_rows rows", form, row)
      row.to_i
    end

    # Returns the indexes among +rows+ that a sheet can have, and warns about the first of the others.
    #
    # @api private
    #: (Array[Integer] rows, String context) -> Array[Integer]
    def self.rows_of_sheet(rows, context)
      inside, outside = rows.partition { |row| row.between?(0, MAX_ROW - 1) }
      warn_unwritten_value("#{context}: the index #{outside.first} is no row of a sheet, 0..#{MAX_ROW - 1}") if outside.any?
      inside
    end

    # Warns about rows that group_rows was given and that the sheet does not have.
    #
    # @api private
    #: (Array[Integer] rows) -> void
    def self.warn_unwritten_groups(rows)
      return if rows.empty?

      warn_unwritten_value("group_rows is given the row #{rows.min}#{" and #{rows.size - 1} more" if rows.size > 1}, which the sheet does not have; write such a row with row([])")
    end

    # Warns about a sheet that has both kinds of panes.
    #
    # @api private
    #: (untyped freeze_pane, untyped split_pane) -> void
    def self.warn_two_panes(freeze_pane, split_pane)
      warn_unwritten_value("split_pane is not written next to freeze_pane; a sheet has one of them") if freeze_pane && split_pane
    end

    # Returns the panes that a sheet is divided into, as the file format names them. The top left one is there without any division.
    #
    # @api private
    #: (untyped freeze_pane, untyped split_pane) -> Array[String]
    def self.panes_of(freeze_pane, split_pane)
      freeze = freeze_pane.to_h
      split = split_pane.to_h
      rows, columns = (freeze.empty? ? split.values_at(:y_split, :x_split) : freeze.values_at(:row, :column)).map { |size| size.is_a?(Numeric) && size.positive? }
      ["topLeft", ("bottomLeft" if rows), ("topRight" if columns), ("bottomRight" if rows && columns)].compact
    end

    # Returns the +selections+ of a sheet that gets other panes: those of the panes it still has, or
    # without one of these the last selection, for the sheet as a whole. Excel writes that of the active pane last.
    #
    # @api private
    #: (Array[Elements::Selection] selections, untyped freeze_pane, untyped split_pane) -> Array[Elements::Selection]
    def self.selections_in_panes(selections, freeze_pane, split_pane)
      panes = panes_of(freeze_pane, split_pane)
      held = selections.select { |selection| selection.pane.nil? || panes.include?(Elements::Enums.to_xml(:pane, selection.pane)) }
      held.empty? ? selections.last(1).map { |selection| selection.with(pane: nil) } : held
    end

    # Normalizes page margins, given in inches, into a compact hash.
    #
    # @param left [Float, Integer, nil]
    # @param right [Float, Integer, nil]
    # @param top [Float, Integer, nil]
    # @param bottom [Float, Integer, nil]
    # @param header [Float, Integer, nil]
    # @param footer [Float, Integer, nil]
    # @return [Hash{Symbol => Float, Integer}]
    # @raise [ArgumentError] If a margin is not a finite number of at least 0.
    #: (?left: (Float | Integer)?, ?right: (Float | Integer)?, ?top: (Float | Integer)?, ?bottom: (Float | Integer)?, ?header: (Float | Integer)?, ?footer: (Float | Integer)?) -> Hash[Symbol, Float | Integer]
    def self.normalize_page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      margins = { left: left, right: right, top: top, bottom: bottom, header: header, footer: footer }.compact
      Elements::AttributeTypes.check!(Elements::PageMargins, margins)
    end

    # Returns the range that a keyword gives in place of +range+, the first argument of +context+, or
    # +range+ when the keyword is not given. Two ranges that differ warn.
    #
    # @api private
    #: (String range, untyped given, String context) { (untyped) -> String } -> String
    def self.second_range(range, given, context)
      return range if given.nil?

      given = yield(given)
      warn_unwritten_value("#{context} is given the range #{range} and the range #{given}") unless given == range
      given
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
    # @raise [ArgumentError] If +style_info:+ is a style name and +style:+ is given too.
    #: (String | Symbol ref, columns: untyped, ?name: (String | Symbol)?, ?display_name: (String | Symbol)?, ?style: untyped, **untyped opts) -> Hash[Symbol, untyped]
    def self.normalize_table_options(ref, columns:, name: nil, display_name: nil, style: nil, **opts)
      ref = second_range(range_ref!(ref, context: "table"), opts[:ref], "table") { |given| range_ref!(given, context: "table") }
      opts = opts.except(:ref)
      opts = validate_allowed_keywords(opts, allowed: TABLE_KEYS, context: "table").compact
      # The flag shows the row, so there is one unless its number is given.
      opts[:totals_row_count] ||= 1 if opts[:totals_row_shown]
      check_option_types(:table, { name: name, display_name: display_name, **opts })
      TABLE_UNWRITTEN_KEYS.each { |key| warn_unwritten_keyword(key, nil, "table") if opts.key?(key) }
      # The number of a table is that of its part. One that is kept says that the table was read from a file.
      opts.delete(:id)
      filter = opts[:auto_filter]
      warn_value("table auto_filter", "true, false, or a Hash of ref:", filter) unless [nil, true, false].include?(filter) || (filter.is_a?(Hash) && filter[:ref])
      table_filter_options!(opts, ref)
      # false is a table without a style.
      opts[:style_info] = style if style == false
      style ||= nil
      { style: style, style_info: opts[:style_info] }.each do |key, given|
        next if !given || [String, Symbol, Hash, Elements::TableStyleInfo].any? { |kind| given.is_a?(kind) }

        reject_value("table #{key}", "the name of a table style, or a Hash of name: and the flags of the style", given)
      end
      style = written_options(style, Elements::TableStyleInfo, "table style")
      opts[:style_info] = written_options(opts[:style_info], Elements::TableStyleInfo, "table style_info") if opts[:style_info]
      [style, opts[:style_info]].grep(Hash) { |given| warn_criterion_values(given, TABLE_STYLE_VALUES, "table style_info") }
      case (style_name = opts[:style_info])
      when String, Symbol
        raise ArgumentError, "table takes :style_info or :style, not both" if style

        # A style name is the style of that name, with the flags given next to it.
        opts[:style_info] = { name: style_name.to_s, **opts.slice(*TABLE_STYLE_FLAGS) }
      end

      columns = case columns when Array then columns else [columns] end
      {
        ref: ref,
        columns: columns.map { |column| normalize_table_column(column) },
        name: name && Ooxml::Utils.utf8_text(name.to_s),
        display_name: display_name && Ooxml::Utils.utf8_text(display_name.to_s),
        style: style
      }.compact.merge(opts.to_h { |key, value| [key, key == :totals_row_count ? value.to_i : value] })
    end

    # Replaces the criteria of the filter of a table and its sort state by what a table holds of them,
    # taken as filter_column and sort_state take them for a sheet.
    #
    # @raise [ArgumentError] If either is of another kind.
    # @api private
    #: (Hash[Symbol, untyped] opts, String ref) -> void
    def self.table_filter_options!(opts, ref)
      criteria = opts[:filter_columns]
      unless criteria.nil?
        raise ArgumentError, "table filter_columns takes a Hash of criteria by the 0-based index of their column in the table, got #{criteria.inspect}" unless criteria.is_a?(Hash) && criteria.keys.all? { |index| index.is_a?(Integer) && !index.negative? }

        opts[:filter_columns] = criteria.transform_values { |filter| filter_criteria(filter) }
        unfiltered = opts[:auto_filter] == false || (opts[:header_row_count].to_s == "0" && !opts[:auto_filter].is_a?(Hash))
        warn_unwritten_value("filter_columns is given for the table on #{ref}, which has no filter, and is not written") if criteria.any? && unfiltered
        _top, left, _bottom, right = parse_merge_bounds(ref)
        beside = criteria.keys.find { |index| index > right.to_i - left.to_i }
        warn_unwritten_value("filter_columns #{beside} filters nothing; the table on #{ref} has #{right.to_i - left.to_i + 1} columns, counted from 0") if beside
      end
      state = opts[:sort_state]
      return if state.nil?

      reject_value("table sort_state", "a Hash of ref: and conditions:, or an Elements::SortState", state) unless state.is_a?(Hash) || state.is_a?(Elements::SortState)
      opts[:sort_state] = given_sort_state(nil, nil, state.to_h)
    end

    # Returns the options of a part given as a Hash with Symbol keys and without the ones that +klass+
    # does not have, which it warns for, and another value as it is.
    #
    # @api private
    #: (untyped options, Class klass, String context) -> untyped
    def self.written_options(options, klass, context)
      return options unless options.is_a?(Hash)

      options = symbol_keys(options)
      unknown = options.keys - klass.const_get(:ALLOWED_KEYWORDS)
      unknown.each { |key| warn_unwritten_keyword(key, nil, context) }
      options.except(*unknown)
    end

    # Returns what a chart keeps of a cell with +value+: the serial number of a date, the value that is
    # given with a formula, and another value as it is.
    #
    # @api private
    #: (untyped value, date1904: untyped) -> untyped
    def self.chart_cell_value(value, date1904:)
      value = value.cached_value if value.is_a?(Elements::Formula)
      return value unless date?(value)

      system = date1904 ? true : false
      value.respond_to?(:hour) ? Ooxml::Utils.datetime_to_serial(value, date1904: system) : Ooxml::Utils.date_to_serial(value, date1904: system)
    end

    # Returns the range of the filter of a table on +ref+: the range of the table without its totals
    # rows, which a filter would hide and sort with the data.
    #
    # @api private
    #: (String ref, untyped totals_row_count) -> String
    def self.table_filter_ref(ref, totals_row_count)
      totals = totals_row_count.to_i
      totals.positive? ? ref.sub(/\d+\z/) { |last| (last.to_i - totals).to_s } : ref
    end

    # Returns the keywords given to {Elements::Table#with} with those that follow from them. A
    # display name that is the name of the table, and a filter on the rows of the table, are the
    # ones a new name and a new range have too.
    #
    # @param changes [Hash{Symbol => Object}]
    # @param table [Elements::Table]
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (Hash[Symbol, untyped] changes, Elements::Table table) -> Hash[Symbol, untyped]
    def self.held_table_changes(changes, table)
      made = {} #: Hash[Symbol, untyped]
      columns = changes[:columns]
      made[:columns] = columns.map { |column| column.is_a?(String) || column.is_a?(Symbol) ? { name: column.to_s } : column } if columns.is_a?(Array)
      made[:display_name] = changes[:name] if changes[:name] && !changes.key?(:display_name) && table.display_name == table.name
      ref = changes.fetch(:ref, table.ref)
      filter = table.auto_filter
      follows = !changes.key?(:auto_filter) && filter.is_a?(Hash) && filter[:ref] == table_filter_ref(table.ref.to_s, table.totals_row_count)
      totals = changes.fetch(:totals_row_count) { changes[:totals_row_shown] && table.totals_row_count.to_i.zero? ? 1 : table.totals_row_count }
      made[:auto_filter] = { **filter, ref: table_filter_ref(ref, totals) } if follows && ref.is_a?(String)
      { **changes, **made }
    end

    # Warns for the keywords of a table that +style_info:+ replaces: the style name as +style:+ and
    # the four flags of the style next to it. A table calls this where the caller gives its keywords,
    # so that what a builder has stored does not warn again.
    #
    # @api private
    #: (untyped style, Hash[untyped, untyped] opts) -> nil
    def self.warn_table_style_keywords(style, opts)
      warn_deprecated_keyword(:style, :style_info, "table") if style
      opts.each_key do |key|
        flag = key.to_sym
        warn_deprecated_keyword(flag, "style_info: { #{flag}: }", "table") if TABLE_STYLE_FLAGS.include?(flag)
      end
      nil
    end

    # Returns the columns of a table with the keywords that 0.4.0 renames under the names in use,
    # and warns for each one given under the name that 0.4.0 rejects. A table takes its columns
    # through this once, where the caller gives them, so that what a builder has stored does not
    # warn again. A column that is not a Hash is returned as it is.
    #
    # @api private
    #: (untyped columns, ?String context) -> untyped
    def self.rename_table_columns(columns, context = "table column")
      case columns
      when Array then columns.map { |column| rename_table_columns(column, context) }
      when Hash
        column = symbol_keys(columns)
        warn_unwritten_keyword(:id, nil, context) if column.key?(:id)
        rename_keywords(column.except(:id), TABLE_COLUMN_KEYWORDS, context)
      # A column that was read has a number, which a table gives anew.
      when Elements::TableColumn then columns.to_h.compact.except(:id)
      else columns
      end
    end

    # Returns the name of a table column, or its options with names and formulas as Strings.
    # The formula of a calculated column given as formula is returned as calculated_column_formula,
    # the name a table column has for it, and not under formula. Warns about values of other types.
    #
    # @api private
    #: (untyped column) -> (String | Hash[Symbol, untyped])
    def self.normalize_table_column(column)
      case column
      when Hash
        column = validate_allowed_keywords(column, allowed: TABLE_COLUMN_KEYS, context: "table column", renamed: TABLE_COLUMN_KEYWORDS)
        validate_enum_fields!(column, { totals_row_function: :totals_row_function })
        warn_criterion_values(column, TABLE_COLUMN_VALUES, "table column")
        column.slice(:name).each { |key, name| column[key] = own_text(name.to_s) }
        others = [column.delete(:formula), column.delete(:data_formula)]
        formula = [column[:calculated_column_formula], *others].compact.first
        column[:calculated_column_formula] = formula_string(formula) unless formula.nil?
        total = column[:totals_row_formula]
        total.nil? ? column : { totals_row_function: :custom, **column, totals_row_formula: formula_string(total) }
      else
        warn_criterion_values({ name: column }, TABLE_COLUMN_VALUES, "table column")
        own_text(column.to_s)
      end
    end

    # Converts a cell range (e.g. "A1:B2" or "A1") to an absolute reference format (e.g. "$A$1:$B$2" or "$A$1").
    #
    # @param range [String]
    # @return [String]
    #: (String range) -> String
    def self.absolute_range(range)
      range.gsub(/(?:\$)?([A-Z]+)(?:\$)?(\d+)\b/, '$\1$\2')
    end

    # A cell reference with the markers of an absolute reference before its column, its row, or both.
    ABSOLUTE_CELL_REFERENCE = /\A\$?([A-Za-z]+)\$?(\d+)\z/
    private_constant :ABSOLUTE_CELL_REFERENCE

    # Returns a cell reference without the markers of an absolute reference ("$A$1" as "A1").
    # A String or a Symbol that is not such a reference is returned as a String, for the caller
    # to reject, and a value of another kind as nil.
    #
    # @param ref [Object] A cell reference as a String or a Symbol.
    # @return [String, nil]
    #: (untyped ref) -> String?
    def self.relative_reference(ref)
      case ref
      when String, Symbol then ref.to_s.b.sub(ABSOLUTE_CELL_REFERENCE, '\1\2')
      end
    end

    # Returns the reference of the cell that a reader of a sheet is asked about, "A1" for "$a$1" and
    # for row 0 and column "A". What names no cell finds nothing, with a warning.
    #
    # @param method [Symbol] The method that is asked.
    # @param ref_or_row [String, Symbol, Integer] The reference, or the 0-based index of a row with a column.
    # @param column [Integer, String, Symbol, nil]
    # @param ranges [Boolean] Whether a range is taken as well.
    # @api private
    #: (Symbol method, untyped ref_or_row, untyped column, ?ranges: bool) -> String
    def self.lookup_reference(method, ref_or_row, column, ranges: false)
      if column
        warn_unwritten_value("#{method} takes the index of a row from 0 with a column, got #{ref_or_row.inspect}") unless ref_or_row.is_a?(Integer) && !ref_or_row.negative?
        return "#{Elements::Cell._column_letter(Elements::Cell._column_index(column))}#{ref_or_row.to_s.to_i + 1}"
      end

      parts = ref_or_row.to_s.upcase.split(":", -1).map { |part| relative_reference(part) }
      known = parts.size.between?(1, ranges ? 2 : 1) && parts.all? { |part| Elements::Cell._parse_ref(part) }
      warn_unwritten_value("#{method} takes the reference of a cell#{" or a range" if ranges}, got #{ref_or_row.inspect}") unless known
      parts.join(":")
    end

    # Returns the links of +links+ that are on a range, each after the rows and the columns of the range.
    #
    # @api private
    #: (Hash[String, untyped] links) -> Array[Array[untyped]]
    def self.range_links(links)
      links.filter_map do |ref, link|
        next unless ref.include?(":")

        first, last = ref.split(":").map { |part| Elements::Cell._parse_ref(part) }
        [first[0], last[0], first[1], last[1], link].freeze if first && last
      end.freeze
    end

    # Returns the first link of +range_links+ whose range holds the cell +ref+, or nil.
    #
    # @api private
    #: (Array[Array[untyped]] range_links, String ref) -> untyped
    def self.covering_link(range_links, ref)
      row, column = Elements::Cell._parse_ref(ref) unless range_links.empty?
      return unless row && column

      range_links.each { |top, bottom, left, right, link| return link if row.between?(top, bottom) && column.between?(left, right) }
      nil
    end

    # Column letters with the marker of an absolute reference before them.
    ABSOLUTE_COLUMN = /\A\$([A-Za-z]+)\z/
    private_constant :ABSOLUTE_COLUMN

    # Returns column letters without the marker of an absolute reference ("$A" as "A").
    # A value that is not such letters is returned as it is, for the caller to take or reject.
    #
    # @param column [Object] Column letters as a String or a Symbol, or a column index.
    # @return [Object]
    #: (untyped column) -> untyped
    def self.relative_column(column)
      case column
      when String, Symbol then column.to_s.b[ABSOLUTE_COLUMN, 1] || column
      else column
      end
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
        index = hash_column(k)
        previous = cells_array.at(index)
        warn_repeated_column("row", index, previous) unless previous.nil?
        cells_array[index] = v
      end
      cells_array
    end

    # Returns the 0-based index of the column that a key of a row given as a Hash names. A word such as
    # :name would be one of the columns after millions of others, for which there is no memory.
    #
    # @api private
    #: (untyped key) -> Integer
    def self.hash_column(key)
      index = Elements::Cell._column_index(key)
      return index if index < MAX_COLUMN || key.to_s.match?(/\d/)

      raise ArgumentError, "the keys of a row given as a Hash are columns, such as \"A\" or 0, and #{key.inspect} is none; give the values of a record as an Array"
    end

    # Warns that a Hash of columns has two keys for one column, of which only the last is written.
    #
    # @api private
    #: (String what, Integer index, untyped unwritten) -> nil
    def self.warn_repeated_column(what, index, unwritten)
      Deprecation.warn("#{what} has two keys for column #{Elements::Cell._column_letter(index)}, and #{unwritten.inspect} is not written. " \
                       "It will raise ArgumentError in version 0.4.0.", uplevel: nil)
    end

    # Warns that a column is given as a String of digits, which reads as the number of a column that is
    # counted from 1 and is taken as an index that is counted from 0.
    #
    # @api private
    #: (String | Symbol column, Integer index) -> nil
    def self.warn_digit_column(column, index)
      Deprecation.warn("The column #{column.inspect} is taken as the index #{index}, which is column #{Elements::Cell._column_letter(index)}. " \
                       "It will raise ArgumentError in version 0.4.0; pass the letters of the column or an Integer.", uplevel: nil)
    end

    # What row in Xlsxrb.build and in a stream reads from values that are neither an Array nor
    # a Hash. Each lists what its row calls, so that a value written today is still written.
    BUILT_ROW_READERS = %i[each_with_index size []].freeze
    STREAMED_ROW_READERS = %i[length []].freeze

    # Raises unless +values+, given to row and neither an Array nor a Hash, can be read as
    # the cells of a row.
    #
    # @param values [Object] The values given to row.
    # @param readers [Array<Symbol>] The methods the row calls on them.
    # @return [void]
    # @raise [ArgumentError] If +values+ lacks one of the methods, as nil does.
    #: (untyped values, Array[Symbol] readers) -> void
    def self.check_row_values!(values, readers)
      if readers.all? { |reader| values.respond_to?(reader) }
        return unless values.is_a?(String) || values.is_a?(Symbol)

        Deprecation.warn("row(#{values.inspect}) in a stream writes each character to a cell of its own; pass row([#{values.inspect}]) to write the text. " \
                         "It will raise ArgumentError in version 0.4.0, as in Xlsxrb.build.", uplevel: nil)
        return
      end

      raise ArgumentError, "row expects an Array or a Hash of cell values, got #{values.inspect}"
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
      # The columns that have a key of their own; the style of a range can be replaced for one of its columns.
      single = {} #: Hash[Integer, untyped]
      styles.each do |k, v|
        check_column_style!(k, v)
        if k.is_a?(Range) || k.is_a?(Array)
          normalize_column_indices(k).each { |index| styles_array[index] = v }
        else
          index = Elements::Cell._column_index(k)
          previous = single[index]
          warn_repeated_column("cell_styles", index, previous) unless previous.nil?
          single[index] = styles_array[index] = v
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

    # Warns when +style+ is not a style: a value of another kind was not written, and a negative index
    # makes a file that is not valid.
    #
    # @param key [Symbol] The keyword that was given.
    # @param style [Object] Its value, not nil.
    # @param context [String] The method that took it.
    # @api private
    #: (Symbol key, untyped style, String context) -> void
    def self.check_style_value(key, style, context)
      return if style?(style)

      form = key.equal?(:cell_styles) ? "a style, or an Array or a Hash of styles, where a style is its name, its index, or a Hash of its options" : "the name of a style, its index, or a Hash of its options"
      warn_value("#{context} #{key}", form, style)
    end

    # Returns +part+ without the attributes among +names+ that a file leaves out: the flags with the value they have
    # without the attribute, and empty texts, lists, and Hashes. A loaded part has nil for them.
    #
    # @api private
    #: (untyped part, ?Array[Symbol] names) -> untyped
    def self.without_defaults(part, names = part.to_h.keys)
      renames = part.class.const_defined?(:RENAMED_ATTRIBUTES) ? part.class.const_get(:RENAMED_ATTRIBUTES) : Elements::EMPTY_HASH
      unwritten = part.to_h.slice(*names).select do |name, value|
        case value
        when true, false
          predicate = :"#{renames.key(name) || name}?"
          part.respond_to?(predicate) ? part.with(name => nil).public_send(predicate) == value : !value
        when String, Hash, Array then value.empty?
        end
      end
      part.with(**unwritten.transform_values { nil })
    end

    # The elements of the outline of a freeform shape (a:custGeom), each with the elements it can hold.
    guides = %w[gd].freeze
    point = %w[pt].freeze
    CUSTOM_GEOMETRY_ELEMENTS = {
      "custGeom" => %w[avLst gdLst ahLst cxnLst rect pathLst].freeze, "avLst" => guides, "gdLst" => guides,
      "ahLst" => %w[ahXY ahPolar].freeze, "ahXY" => %w[pos].freeze, "ahPolar" => %w[pos].freeze, "cxnLst" => %w[cxn].freeze, "cxn" => %w[pos].freeze,
      "pathLst" => %w[path].freeze, "path" => %w[close moveTo lnTo arcTo quadBezTo cubicBezTo].freeze,
      "moveTo" => point, "lnTo" => point, "quadBezTo" => point, "cubicBezTo" => point
    }.freeze
    CUSTOM_GEOMETRY_ATTRIBUTES = %w[
      name fmla gdRefX minX maxX gdRefY minY maxY gdRefR minR maxR gdRefAng minAng maxAng
      x y ang l t r b w h fill stroke extrusionOk wR hR stAng swAng
    ].freeze
    private_constant :CUSTOM_GEOMETRY_ELEMENTS, :CUSTOM_GEOMETRY_ATTRIBUTES

    # Returns the outline of a freeform shape as a shape holds it under +custom_geometry+: a Hash of
    # the +name+, the +attributes+, and the +children+ of the element a:custGeom, with what the
    # file format has in each element only, or nil for a value that is no such outline.
    #
    # @api private
    #: (untyped element, ?Array[String] allowed) -> Hash[Symbol, untyped]?
    def self.custom_geometry(element, allowed = ["custGeom"])
      name, attributes, children = element.values_at(:name, :attributes, :children) if element.is_a?(Hash)
      return unless allowed.include?(name) && attributes.is_a?(Hash) && children.is_a?(Array)

      inner = CUSTOM_GEOMETRY_ELEMENTS.fetch(name, [])
      {
        name: name, attributes: attributes.select { |key, value| CUSTOM_GEOMETRY_ATTRIBUTES.include?(key) && value.is_a?(String) }.freeze,
        children: children.filter_map { |child| custom_geometry(child, inner) }.freeze
      }.freeze
    end

    # @raise [ArgumentError] If +geometry+ is neither nil nor an outline that {custom_geometry} returns.
    # @api private
    #: (untyped geometry) -> void
    def self.custom_geometry!(geometry)
      return if geometry.nil? || custom_geometry(geometry)

      raise ArgumentError, "Invalid shape custom_geometry: #{geometry.inspect} (expected the one of a shape that was read)"
    end

    # Returns the preset of a shape that a builder is given, or nil for one with the outline of a
    # freeform shape, which is written where the default preset is.
    #
    # @raise [ArgumentError] If the preset is not one of the file format, or +custom_geometry:+ is not
    #   the outline of a shape that was read.
    # @api private
    #: (untyped preset, untyped geometry) -> Symbol?
    def self.shape_preset(preset, geometry)
      preset = Elements::Enums.normalize_input!(:shape_preset, preset, name: :preset) || raise(ArgumentError, "Invalid preset: nil (expected a canonical Symbol)")
      return preset if geometry.nil?

      custom_geometry!(geometry)
      return if preset == :rect

      warn_unwritten_keyword(:custom_geometry, nil, "shape with preset:")
      preset
    end

    # The options of a shape that say no more than their absence when they are off or empty.
    SHAPE_OPTIONS_OFF = %i[
      hidden published macro textlink adjust_values text_font text_end_para_rpr
    ].freeze
    private_constant :SHAPE_OPTIONS_OFF

    # Returns the options of a shape without the ones that are off or empty, which a loaded shape does not have.
    #
    # @api private
    #: (Hash[Symbol, untyped] shape) -> Hash[Symbol, untyped]
    def self.written_shape(shape)
      written = shape.reject { |name, value| SHAPE_OPTIONS_OFF.include?(name) && [false, "", {}, []].include?(value) }
      %i[f_locks_text no_grp no_rot].each { |name| written[name] = false if written[name].eql?(0) }
      written
    end

    # Returns the core properties of a workbook without empty texts, which a loaded workbook does not have.
    #
    # @api private
    #: (Hash[Symbol, untyped] properties) -> Hash[Symbol, untyped]
    def self.written_core_properties(properties)
      properties.reject { |_name, value| value == "" }
    end

    # Returns the properties of the application without empty lists.
    #
    # @api private
    #: (Hash[Symbol, untyped] properties) -> Hash[Symbol, untyped]
    def self.written_app_properties(properties)
      properties.reject { |name, value| %i[heading_pairs titles_of_parts].include?(name) && [false, {}, []].include?(value) }
    end

    # Returns a frozen copy of the options of a style, whose nested Hashes are copies, too.
    #
    # @api private
    #: (Hash[untyped, untyped] options) -> Hash[untyped, untyped]
    def self.frozen_options(options)
      options.transform_values { |value| value.instance_of?(Hash) ? frozen_options(value) : value }.freeze
    end

    # Tells whether +style+ is the name of a style, the index of a cell format, or a Hash of options.
    #
    # @api private
    #: (untyped style) -> bool
    def self.style?(style)
      case style
      when String, Symbol, Hash then true
      when Integer then !style.negative?
      else false
      end
    end

    # Style names that select the workbook's default cell format.
    DEFAULT_STYLE_NAMES = [:default, :none, "default", "none"].freeze

    # Returns the candidate closest to +word+ (by DidYouMean), or nil.
    #
    # @param word [Object] What was given for the name, usually a String or a Symbol.
    # @param candidates [Array<String, Symbol>]
    # @return [String, nil]
    #: (untyped word, Array[String | Symbol] candidates) -> String?
    def self.closest_name(word, candidates)
      return unless defined?(DidYouMean::SpellChecker)

      DidYouMean::SpellChecker.new(dictionary: candidates.map(&:to_s)).correct(word).first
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
      return if DEFAULT_STYLE_NAMES.include?(name)

      case name
      when String, Symbol then return if defined_names.include?(name.to_s)
      else return
      end

      user_names = defined_names.map { |defined, _| defined }.reject { |defined| defined.start_with?("__") }.sort
      message = "Undefined style #{name.inspect}"
      suggestion = closest_name(name, user_names)
      message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
      message << (user_names.empty? ? " (no styles are defined; define one with style(name, ...))" : " (defined styles: #{user_names.map { |defined| defined.to_sym.inspect }.join(", ")})")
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

    # Returns the base format of the style +name+ if it is the variant for dates of one of the named cell
    # styles, whose base formats +xf_ids+ has: a cell with the variant has the named style too.
    #
    # @api private
    #: (String name, Hash[String, Integer] xf_ids) -> Integer
    def self.named_xf_id(name, xf_ids)
      base = name.delete_suffix("__xlsxrb_date").delete_suffix("__xlsxrb_time")
      base == name ? 0 : xf_ids.fetch(base, 0)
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
      raise ArgumentError, "Row height #{height} must be between 0 and 409.5 points (Excel limitation)" if height && (height.negative? || height > 409.5)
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

    # Returns the name of a sheet as a reference gives it, in quotes or without: the opposite of {quote_sheet_name}.
    #
    # @api private
    #: (String name) -> String
    def self.unquoted_sheet_name(name)
      name.start_with?("'") && name.end_with?("'") ? name[1..-2].to_s.gsub("''", "'") : name
    end

    # Returns the formula of the defined name that holds the print area +range+ of a sheet: each of
    # its comma-separated areas in absolute form after the name of the sheet, as Excel requires. A
    # formula in place of the areas is the value itself.
    #
    # @param sheet_name [String]
    # @param range [String] One or more A1 ranges, as {validate_print_area!} takes them.
    # @return [String]
    # @api private
    #: (String sheet_name, String range) -> String
    def self.print_area_formula(sheet_name, range)
      return range if range.include?("(")

      quoted = quote_sheet_name(sheet_name)
      range.split(",").map { |area| "#{quoted}!#{canonical_run(area)&.gsub(/(?<=\A|:)/, "$") || absolute_range(area.strip)}" }.join(",")
    end

    # One area of a reference to several, which a comma ends unless it is in a quoted sheet name.
    REFERENCE_AREA = /(?:'(?:''|[^'])*+'|[^',])+/
    private_constant :REFERENCE_AREA

    # Returns the areas of +formula+, the value of a print area or of print titles, without the sheet
    # names and the markers of an absolute reference.
    #
    # @param formula [String]
    # @return [Array<String>]
    # @api private
    #: (String formula) -> Array[String]
    def self.reference_areas(formula)
      formula.scan(REFERENCE_AREA).map { |area| area.to_s.sub(/\A\s*(?:'(?:''|[^'])*'|[^!]+)!/, "").delete("$").strip }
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
    # @param sheet [String, nil] The sheet that was given.
    # @param default_sheet [String, nil] The sheet that a range without one is on.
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
    #: (?untyped value, ?sheet: untyped, ?columns: untyped, ?rows: untyped, ?range: untyped, ?default_sheet: untyped) -> String
    def self.normalize_defined_name_value(value = nil, sheet: nil, columns: nil, rows: nil, range: nil, default_sheet: nil)
      given = { "the value" => value, "range:" => range, "columns: or rows:" => columns || rows }.compact
      warn_unwritten_value("defined_name takes one of #{given.keys.join(" and ")}, not both") if given.size > 1
      if range
        value = range
      elsif columns || rows
        warn_whole_rows("defined_name") if columns.nil?
        columns ||= 0
        columns = column_run(columns.is_a?(Range) ? columns : (columns..columns))
        rows = row_run(rows.is_a?(Range) ? rows : (rows..rows), "defined_name rows") if rows
        value = if rows
                  area_ref([columns.begin, columns.end], [rows.begin, rows.end])
                else
                  "#{Elements::Cell._column_letter(columns.begin)}:#{Elements::Cell._column_letter(columns.end)}"
                end
      end

      warn_value("the value of a defined name", "a formula, a number, true, false, or a date", value) unless formula_value?(value)
      str = formula_string(value)
      absolute = format_absolute_reference(str)
      warn_unwritten_value("defined_name sheet: #{sheet.inspect} is not written, because #{str} is not a range of cells without a sheet") if sheet && !absolute
      return str unless absolute

      sheet ||= default_sheet
      sheet ? "#{quote_sheet_name(sheet)}!#{absolute}" : absolute
    end

    # Returns +formula+ without the "=" that starts a formula typed into a cell. A file holds the
    # formula of a conditional format, a data validation, a defined name, or a table column
    # without it, as it holds the formula of a cell. One "=" is removed. A Date or a Time is
    # returned as {date_formula} writes it, a number and a flag as a formula has them, and a value
    # of another kind as it is.
    #
    # @api private
    # @param formula [Object]
    # @return [Object]
    #: (untyped formula) -> untyped
    def self.formula_text(formula)
      case formula
      when String, Symbol then Ooxml::Utils.utf8_text(formula.to_s).delete_prefix("=")
      when true, false then formula.to_s.upcase
      when Numeric then formula.to_s
      else date?(formula) ? date_formula(formula) : formula
      end
    end

    # Returns {formula_text} of a formula of a data validation of the type +type+. A rule for the
    # time of day compares with a time without a date.
    #
    # @api private
    #: (untyped formula, untyped type) -> untyped
    def self.condition_formula(formula, type)
      type == :time && date?(formula) && formula.respond_to?(:hour) ? time_formula(formula) : formula_text(formula)
    end

    # A date or a time of day as people write them, which is a subtraction, a division, or a range of
    # rows in a formula.
    DATE_TEXT = %r{\A(?:\d{4}([-/])\d{1,2}\1\d{1,2}|\d{1,2}([-/])\d{1,2}\2\d{4}|(?!00?:)\d{1,2}:(?!00)\d{2})\z}
    private_constant :DATE_TEXT

    # Warns for a date or a time given as text to a rule that compares cells with a formula.
    #
    # @api private
    #: (untyped formula, String where) -> void
    def self.warn_date_text(formula, where)
      return unless formula.is_a?(String) && formula.match?(DATE_TEXT)

      warn_unwritten_value("#{formula.inspect} in #{where} is no date or time but #{formula.include?(":") ? "a range of rows" : "a calculation"}; give a Date or a Time")
    end

    # Returns {formula_text} of +formula+ as a String, whatever is given.
    #
    # @api private
    #: (untyped formula) -> String
    def self.formula_string(formula)
      text = formula_text(formula)
      text.is_a?(String) ? text : formula_text(formula.to_s)
    end

    # Tells whether {formula_text} makes a formula of +value+.
    #
    # @api private
    #: (untyped value) -> bool
    def self.formula_value?(value)
      case value
      when String, Symbol, Integer, true, false then true
      when Numeric then value.to_f.finite?
      else date?(value)
      end
    end

    # Tells whether +value+ is a Date or a Time, or claims to be a Time as ActiveSupport::TimeWithZone does.
    #
    # @api private
    #: (untyped value) -> bool
    def self.date?(value)
      value.is_a?(Date) || value.is_a?(Time)
    end

    # Returns the formula that gives the date +value+, such as <tt>DATE(2024,1,31)</tt> or
    # <tt>DATE(2024,1,31)+TIME(9,30,0)</tt>. It gives the serial number of the date system that the
    # workbook has. A time is taken by its wall clock, as in a cell.
    #
    # @api private
    # @param value [Date, Time]
    # @return [String]
    # @raise [ArgumentError] If a file cannot hold the date.
    #: (untyped value) -> String
    def self.date_formula(value)
      raise ArgumentError, "#{value} is outside the dates of a formula, 1900-01-01 to 9999-12-31" unless value.year.between?(1900, 9999)

      date = "DATE(#{value.year},#{value.month},#{value.day})"
      value.respond_to?(:hour) ? "#{date}+#{time_formula(value)}" : date
    end

    # Returns the formula that gives the time of day of +value+, such as <tt>TIME(9,30,0)</tt>.
    #
    # @api private
    # @param value [Time, DateTime]
    # @return [String]
    #: (untyped value) -> String
    def self.time_formula(value)
      "TIME(#{value.hour},#{value.min},#{value.sec})"
    end

    # A reference to the row of the formula in the short form Excel shows in its formula bar:
    # "[@]", "[@Name]", "[@[Name]]", or "[@[First]:[Last]]", after a table name or without one.
    # A string literal and a quoted sheet name are matched first, so that nothing inside them is.
    THIS_ROW_REFERENCE = /"(?:[^"]|"")*"|'(?:[^']|'')*'|((?<![\p{L}\p{N}_.\\])[\p{L}_\\][\p{L}\p{N}_.\\]*)?\[@(\[(?:[^\[\]']|'.)*\](?::\[(?:[^\[\]']|'.)*\])?|[^\[\]]*)\]/
    private_constant :THIS_ROW_REFERENCE

    # Returns the formula of a table column with each reference to the row of the formula in the
    # form a file holds: "[@Qty]*[@Price]" becomes "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]"
    # for the table Sales. Excel shows and takes the short form and does not open a file that holds it.
    # A reference that names its table keeps that name, and a value that is not a String is returned as it is.
    #
    # @api private
    # @param formula [Object]
    # @param table_name [String] The display name of the table of the column.
    # @return [Object]
    #: (untyped formula, String table_name) -> untyped
    def self.this_row_references(formula, table_name)
      return formula unless formula.is_a?(String)

      formula.gsub(THIS_ROW_REFERENCE) do |match|
        column = Regexp.last_match(2)
        next match unless column

        table = Regexp.last_match(1) || table_name
        if column.empty?
          "#{table}[#This Row]"
        elsif column.start_with?("[")
          "#{table}[[#This Row],#{column}]"
        else
          "#{table}[[#This Row],[#{column}]]"
        end
      end
    end

    # Normalizes print titles repeating row specification to an Excel range string (e.g. "1:2").
    # Accepts 0-based Integer, 0-based Range, or 1-based Excel range string, also of one row and with
    # the markers of an absolute reference ("1", "$1:$2").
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
        run = row_run(rows, "print_titles rows")
        "#{run.begin + 1}:#{run.end + 1}"
      else
        printed_run(rows)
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
        run = column_run(columns)
        "#{Elements::Cell._column_letter(run.begin)}:#{Elements::Cell._column_letter(run.end)}"
      else
        printed_run(columns).upcase
      end
    end

    # Returns a range of rows or columns that is given as text, without the markers of an absolute
    # reference and with both of its ends.
    #
    # @api private
    #: (untyped text) -> String
    def self.printed_run(text)
      text = text.to_s.delete("$ ")
      text.include?(":") ? text : "#{text}:#{text}"
    end

    # Returns the formula of the defined name that holds the print titles of a sheet.
    #
    # @param sheet_name [String]
    # @param rows [String, nil] Range of rows, e.g. "1:2".
    # @param columns [String, nil] Range of columns, e.g. "A:B".
    # @return [String] Empty for a sheet without print titles.
    # @api private
    #: (String sheet_name, String? rows, String? columns) -> String
    def self.print_titles_formula(sheet_name, rows, columns)
      quoted = quote_sheet_name(sheet_name)
      [normalize_print_titles_columns(columns), normalize_print_titles_rows(rows)].compact.map { |run| "#{quoted}!$#{run.sub(":", ":$")}" }.join(",")
    end

    # Normalizes data validation arguments (sqref, coordinate targeting, list arrays, input/error message inference).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [DataValidationBuilder]
    # @return [Array<Hash>]
    #: (?(String | Symbol)? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_data_validation(sqref = nil, **opts)
      if block_given?
        builder = DataValidationBuilder.new(chosen_sqref(sqref, opts, "data validation"), **opts)
        yield builder
        opts = builder.to_h
        sqref = nil
      end
      sqrefs = target_sqrefs(sqref, opts, "data validation")
      opts = opts.except(*TARGET_KEYS)

      case list = opts.delete(:list)
      when Array
        list = list.map { |item| item.is_a?(String) ? Ooxml::Utils.utf8_text(item) : item }
        warn_list_items(list)
        warn_unwritten_value("list: of a data validation has no item, and Excel accepts no value") if list.empty?
        warn_unwritten_value("list: of a data validation is not written next to formula1:; give one of them") if opts[:formula1]
        opts[:type] ||= :list
        # A quote in an item is doubled, as in every text of a formula.
        opts[:formula1] ||= %("#{list.join(",").gsub('"', '""')}")
      when nil then nil
      else warn_unwritten_value("list: of a data validation takes an Array of the items, and #{list.inspect} is not written")
      end

      check_option_types(:data_validation, opts)
      opts.slice(:formula1, :formula2).each do |key, formula|
        warn_date_text(formula, "#{key}: of a data validation")
        opts[key] = condition_formula(formula, opts[:type])
      end

      # Messages are held with the line breaks that reading them from a file gives.
      opts = opts.to_h { |key, value| [key, DV_MESSAGE_KEYS.include?(key) && value ? value.to_s.gsub(/\r\n|\r|_x000a_/i, "\n") : value] }

      # Show the messages that are given unless the caller says otherwise.
      opts = { **opts, show_input_message: true } if opts[:show_input_message].nil? && (opts[:prompt] || opts[:prompt_title])
      opts = { **opts, show_error_message: true } if opts[:show_error_message].nil? && refuses_values?(opts)

      validate_enum_fields!(opts, DATA_VALIDATION_ENUMS)
      opts = validate_strict_keywords(Elements::DataValidation, opts)
      rules = sqrefs.map { |ref| opts.merge(sqref: ref) }
      warn_incomplete_rule("data validation on #{sqrefs[0]}", missing_in_data_validation(opts))
      rules
    end

    # Whether a data validation shows an error for a value that it does not allow, when the caller does
    # not say so with show_error_message:. Excel accepts every value without it, and its own dialog
    # sets it for a new rule. A rule without a type allows every value.
    #
    # @api private
    #: (Hash[Symbol, untyped] rule) -> bool
    def self.refuses_values?(rule)
      given = rule[:show_error_message]
      return given ? true : false unless given.nil?

      ![nil, :none].include?(rule[:type]) || [rule[:list], rule[:error], rule[:error_title]].any?
    end

    # Returns what a data validation lacks, or nil. One without type: and formula1: shows a message.
    #
    # @api private
    #: (Hash[Symbol, untyped] rule) -> String?
    def self.missing_in_data_validation(rule)
      type = rule[:type] || :none
      operator = rule[:operator] || :between
      if type == :none
        "has formula1: and no type:, and Excel accepts every value" if rule[:formula1]
      elsif !rule[:formula1]
        "is of type #{type.inspect} and has no formula1:, and Excel accepts every value"
      elsif !%i[list custom].include?(type) && RANGE_OPERATORS.include?(operator) && !rule[:formula2]
        "has the operator #{operator.inspect}, which needs formula2: next to formula1:"
      end
    end

    # Warns about an item of a data validation list that Excel takes for more than one: a file holds
    # the items as one text with a comma between them.
    #
    # @api private
    #: (Array[untyped] list) -> void
    def self.warn_list_items(list)
      item = list.find { |text| text.to_s.include?(",") } or return
      warn_unwritten_value("The item #{item.inspect} of a data validation list has a comma, at which Excel splits it into more items; " \
                           "write the items to cells and give their range as formula1:")
    end

    # The numbers of a sheet view that are not written when they are 0.
    VIEW_NUMBERS_WITHOUT_ZERO = %i[workbook_view_id zoom_scale_normal zoom_scale_page_layout_view zoom_scale_sheet_layout_view].freeze
    private_constant :VIEW_NUMBERS_WITHOUT_ZERO

    # Returns the attributes of a sheet view, and warns for the ones that are not written.
    #
    # @param options [Hash{Symbol => Object}] The options of the view.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If an option is unknown or has a value of another type.
    # @api private
    #: (Hash[untyped, untyped] options) -> Hash[Symbol, untyped]
    def self.sheet_view_attributes(options)
      view = validate_enum_fields!(validate_strict_keywords(Elements::SheetView, reference_text(options, :top_left_cell)), SHEET_VIEW_ENUMS)
      warn_unwritten_value("sheet_view workbook_view_id: #{view[:workbook_view_id]} is not written; a workbook has one view, 0") if view[:workbook_view_id]&.positive?
      %i[zoom_scale_normal zoom_scale_page_layout_view zoom_scale_sheet_layout_view].each do |key|
        zoom = view[key]
        warn_unwritten_value("sheet_view #{key}: #{zoom} is not written; a zoom is 10 to 400, or 0 for none") if zoom&.between?(1, 9)
      end
      canonical_option!(view, :top_left_cell, "sheet_view", "cell") { |ref| canonical_cell(ref) }
      # A view that is read has nil for what is 0 in each of these.
      view.reject { |key, value| value.eql?(0) && VIEW_NUMBERS_WITHOUT_ZERO.include?(key) }
    end

    # Returns +options+ with a reference that is given as a Symbol as text.
    #
    # @api private
    #: (Hash[untyped, untyped] options, Symbol key) -> Hash[untyped, untyped]
    def self.reference_text(options, key)
      ref = options[key]
      ref.is_a?(Symbol) ? options.merge(key => ref.to_s) : options
    end

    # Replaces a reference among +options+ by its canonical form, which the block returns, or warns where that is nil.
    # An empty text means none.
    #
    # @api private
    #: (Hash[Symbol, untyped] options, Symbol key, String method, String kind) { (untyped) -> String? } -> void
    def self.canonical_option!(options, key, method, kind)
      ref = options[key]
      return if ref.nil?
      return options.delete(key) if ref.to_s.empty?

      canonical = yield(ref)
      warn_unwritten_value("#{method} #{key}: #{ref.inspect} is no #{kind} of a sheet") unless canonical
      options[key] = canonical if canonical
    end

    # Warns about a value that a caller gives and that is not written as given, which 0.4.0 rejects (ADR 0053).
    #
    # @api private
    #: (String problem) -> void
    def self.warn_unwritten_value(problem)
      Deprecation.warn("#{problem}. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
    end

    # Warns about a block that +method+ does not call.
    #
    # @api private
    #: (String method, String instead) -> void
    def self.warn_unused_block(method, instead)
      Deprecation.warn("#{method} does not call its block: #{instead}. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
    end

    # Warns about a page break whose place is no index, or is outside a worksheet, where it breaks nothing.
    #
    # @param method [Symbol] :row_break or :column_break.
    # @param index [Object] The index given.
    # @param limit [Integer] The number of rows or columns of a sheet.
    # @api private
    #: (Symbol method, untyped index, Integer limit) -> void
    def self.warn_break_outside(method, index, limit)
      return warn_value(method.name, "a 0-based index", index) unless index.is_a?(Integer)

      warn_unwritten_value("#{method}(#{index}) is outside a worksheet and gives no page break") unless index.between?(0, limit - 1)
    end

    # Warns about a comment without a text.
    #
    # @api private
    #: (String what, untyped text) -> void
    def self.warn_missing_text(what, text)
      warn_unwritten_value("#{what} has no text and is written empty") if text.nil?
    end

    # Warns about an ignored error that names no error.
    #
    # @api private
    #: (String sqref, Hash[Symbol, untyped] flags) -> void
    def self.warn_no_ignored_error(sqref, flags)
      warn_second_argument(:sqref, sqref, flags[:sqref], "ignored_error")
      flags = flags.except(:sqref)
      warn_unwritten_value("ignored_error on #{sqref} names no error to ignore, such as number_stored_as_text: true") if flags.values.none?
    end

    # Warns for the keyword +key+ that gives what the first argument of +context+ gives, too, unless it
    # is the same, as with the Hash of a value that was read.
    #
    # @api private
    #: (Symbol key, untyped argument, untyped given, String context) -> void
    def self.warn_second_argument(key, argument, given, context)
      warn_unwritten_keyword(key, "the first argument", context) unless given.nil? || given == argument
    end

    # Returns the options of page_setup with Symbol keys and canonical values, and warns for the one
    # that is not written: +id+ names a part with settings of a printer, which a new file does not have.
    #
    # @param opts [Hash, Elements::PageSetup, nil] The options; a value object is taken as it is.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
    # @api private
    #: (untyped opts) -> Hash[Symbol, untyped]
    def self.page_setup_attributes(opts)
      given = validate_enum_fields!(validate_strict_keywords(Elements::PageSetup, opts.respond_to?(:to_h) ? opts.to_h : (opts || {})), PAGE_SETUP_ENUMS)
      warn_unwritten_keyword(:id, nil, "page_setup") if given[:id] && !opts.is_a?(Elements::PageSetup)
      given.reject { |key, value| value.eql?(0) && %i[horizontal_dpi vertical_dpi].include?(key) }
    end

    # Warns about a sparkline without the range of its data, which draws nothing, or without a cell.
    #
    # @param sparklines [Object] What {sparkline_entries} returns.
    # @api private
    #: (untyped sparklines) -> void
    def self.warn_sparklines_without_data(sparklines)
      Array(sparklines).each do |entry|
        cell, data = entry.to_h.values_at(:sqref, :formula)
        if cell.to_s.empty? then warn_unwritten_value("The sparkline of #{data.inspect} has no cell; give it as sqref:")
        elsif data.to_s.empty? then warn_unwritten_value("The sparkline on #{cell} has no data range; give it as formula:")
        end
      end
    end

    # A run of whole columns or rows, which the data of a chart or a sparkline can be.
    WHOLE_LINES = /\A(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})\z/
    private_constant :WHOLE_LINES

    # Returns the reference +cells+ to the data of a chart or a sparkline with the sheet it is on: cells
    # without a sheet are those of the sheet +name+. Excel shows no data for a reference without a sheet.
    # Everything else, such as a name, is returned as it is, without the "=" of a formula.
    #
    # @api private
    #: (untyped cells, String? name) -> untyped
    def self.cells_of_sheet(cells, name)
      return cells unless name && text?(cells)

      reference = cells.to_s.delete_prefix("=")
      return "#{quote_sheet_name(name)}!#{reference}" if canonical_range(reference) || reference.match?(WHOLE_LINES)

      cells.start_with?("=") ? reference : cells
    end

    # Returns the sparklines that {sparkline_entries} returned with the sheet of their data, as {cells_of_sheet} does.
    #
    # @api private
    #: (untyped sparklines, String? name) -> untyped
    def self.sparklines_of_sheet(sparklines, name)
      sparklines&.map do |entry|
        cells = entry.to_h[:formula]
        placed = cells_of_sheet(cells, name)
        placed.equal?(cells) ? entry : { **entry.to_h, formula: placed }
      end
    end

    # Returns the keywords of a chart, as {held_chart_keywords} returned them, with the sheet of the
    # data of each series, as {cells_of_sheet} does.
    #
    # @api private
    #: (Hash[Symbol, untyped] options, String? name) -> Hash[Symbol, untyped]
    def self.chart_of_sheet(options, name)
      series = options[:series]
      return options unless series.is_a?(Array)

      options.merge(series: series.map { |entry| entry.to_h { |key, value| [key, series_reference(key, value, name)] } })
    end

    # Returns the value of a keyword of a chart series with the sheet of the cells that it names. The
    # name of a series is a text, and names a cell when it is given as a formula, such as "=B1".
    #
    # @api private
    #: (Symbol key, untyped value, String? name) -> untyped
    def self.series_reference(key, value, name)
      case key
      when *CHART_REFERENCES then cells_of_sheet(value, name)
      when :name then named_cell(value, name) || value
      when :error_bars then error_bar_references(value, name)
      when :error_bars_list then value.is_a?(Array) ? value.map { |bars| error_bar_references(bars, name) } : value
      else value
      end
    end

    # Returns the reference to the cell that the name of a series gives as a formula, or nil for a text.
    #
    # @api private
    #: (untyped value, String? name) -> String?
    def self.named_cell(value, name)
      return unless text?(value) && value.start_with?("=") && !value.to_s.include?("!")

      cell = cells_of_sheet(value, name)
      cell if cell.to_s.include?("!")
    end

    # Returns error bars with the sheet of their amounts. Amounts that are given as cells are read by
    # Excel for the type :custom alone, which is the type of such error bars when none is given.
    #
    # @api private
    #: (untyped bars, String? name) -> untyped
    def self.error_bar_references(bars, name)
      return bars unless bars.is_a?(Hash)

      amounts = bars.slice(:plus, :minus).compact.transform_values { |cells| cells_of_sheet(cells, name) }
      return bars if amounts.empty?

      { **bars, **amounts, val_type: bars[:val_type] || :custom }
    end

    # Returns the link that hyperlink is given as it keeps it for a sheet, and warns for a value of
    # a type that the link does not take. A link that is a value object gives the options as well.
    #
    # @raise [ArgumentError] If there is no target, or an empty one.
    # @api private
    #: (String cell, untyped url, Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.hyperlink_entry(cell, url, options)
      if url.is_a?(Elements::Hyperlink)
        options = object_options(url, options, {}, "hyperlink")
        url = url.url
      end
      # A URI exists only where the caller has loaded its library.
      url = url.to_s if defined?(URI::Generic) && url.is_a?(URI::Generic)
      validate_hyperlink_target!(url, options[:location])
      check_option_types(:hyperlink, { url: url, **options })
      { cell: cell }.merge({ url: url, **options }.select { |_, value| value }.transform_values { |value| own_text(value.to_s) })
    end

    # Returns the comment that comment is given, and warns for a value of a type that it does not
    # take. A comment that is a value object gives the options as well.
    #
    # @api private
    #: (String cell, untyped text, Hash[Symbol, untyped] options) -> Elements::Comment
    def self.comment_entry(cell, text, options)
      if text.is_a?(Elements::Comment)
        options = object_options(text, options, { author: "Author", visible: false }, "comment")
        text = text.text
      end
      rich = text.is_a?(Elements::RichText)
      check_option_types(:comment, { text: (text unless rich), **options.slice(:author, :visible) })
      warn_missing_text("The comment on #{cell}", text)
      Elements::Comment.new(
        ref: cell, text: rich ? text : text.to_s, author: options.fetch(:author).to_s, visible: options.fetch(:visible) ? true : false,
        **comment_box(cell, options.except(:author, :visible))
      )
    end

    # Returns the options of a part that is given as the value object +object+: those that it holds,
    # and of +options+ those that it lacks. One that differs from what the object holds warns, unless
    # it is the default, which stands for no value.
    #
    # @api private
    #: (untyped object, Hash[Symbol, untyped] options, Hash[Symbol, untyped] defaults, String context) -> Hash[Symbol, untyped]
    def self.object_options(object, options, defaults, context)
      held = object.to_h.slice(*options.keys).compact
      options.each do |key, value|
        next if value.nil? || value == defaults[key] || !held.key?(key) || held[key] == value

        warn_unwritten_keyword(key, "that of the #{context} given", context)
      end
      { **options, **held }
    end

    # Adds +link+ to +links+, the Hashes that hyperlink keeps for a sheet. A second link of a cell
    # replaces the first with a warning; 0.4.0 rejects it (ADR 0053).
    #
    # @param links [Array<Hash>] The links of the sheet.
    # @param cells [Hash{String => Boolean}] The cells that have a link.
    # @param link [Hash] The link, with its cell under +cell:+.
    # @api private
    #: (Array[Hash[Symbol, untyped]] links, Hash[String, bool] cells, Hash[Symbol, untyped] link) -> void
    def self.add_hyperlink(links, cells, link)
      cell = link.fetch(:cell)
      if cells[cell]
        warn_unwritten_value("A second hyperlink on #{cell} replaces the first")
        links.reject! { |other| other[:cell] == cell }
      end
      cells[cell] = true
      links << link
    end

    # Returns the options that a setter such as +page_margins=+ is given, as a Hash. nil and false give none.
    #
    # @raise [ArgumentError] If +value+ is nothing that a Hash can be made of.
    # @api private
    #: (String what, untyped value) -> Hash[untyped, untyped]
    def self.given_options(what, value)
      return {} unless value

      pairs = !value.is_a?(Range) && (!value.is_a?(Array) || value.all?(Array))
      return value.to_h if pairs && value.respond_to?(:to_h)

      reject_value(what, "a Hash of options, or the object that a sheet or a workbook holds for them", value)
    end

    # Warns if +value+ is not what the attribute +name+ of +klass+ takes. nil gives no value.
    #
    # @api private
    #: (untyped klass, Symbol name, untyped value) -> void
    def self.warn_attribute_value(klass, name, value)
      form = value_form(klass::ATTRIBUTE_TYPES.fetch(name), value)
      warn_value("#{name}=", form, value) if form
    end

    # Warns for the value of a custom property that is written with to_s though it is no text.
    #
    # @api private
    #: (untyped value, untyped type) -> void
    def self.warn_custom_property_value(value, type)
      return unless type.nil? || type.equal?(:string)
      return if [String, Symbol, Numeric, Time, Date].any? { |kind| value.is_a?(kind) } || true.equal?(value) || false.equal?(value)

      warn_value("the value of a custom property", "a text, a number, true, false, or a date", value)
    end

    # Returns the name of a style, a protected range, or a defined name as a String, and warns for
    # one that is neither a String nor a Symbol.
    #
    # @api private
    #: (String what, untyped name) -> String
    def self.given_name(what, name)
      return own_text(name) if name.is_a?(String)

      warn_value(what, "a String or a Symbol", name) unless name.is_a?(Symbol)
      name.to_s
    end

    # Warns that a style replaces +held+, the one of the same name with another format. 0.4.0
    # rejects it (ADR 0053). The same format again is the same style, so that code that sets up
    # each sheet can give it each time.
    #
    # @api private
    #: (String name, StyleBuilder? held, StyleBuilder given) -> void
    def self.warn_replaced_style(name, held, given)
      return if held.nil? || held.same_format?(given)

      warn_unwritten_value("A second style named #{name.inspect} with another format replaces the first for what is written after it; give it a name of its own")
    end

    # Adds +property+ to the custom properties of a workbook. A second one of a name replaces the
    # first with a warning; 0.4.0 rejects it (ADR 0053).
    #
    # @api private
    #: (Hash[String, Elements::CustomProperty] properties, Elements::CustomProperty property) -> void
    def self.add_custom_property(properties, property)
      warn_unwritten_value("A second custom property named #{property.name.inspect} replaces the first") if properties.key?(property.name)
      properties[property.name] = property
    end

    # Returns the places of the sheets by the form of their names in which Excel compares them.
    #
    # @api private
    #: (Array[String] names) -> Hash[String, Integer]
    def self.sheet_places(names)
      names.each_with_index.with_object({}) { |(name, index), places| places[excel_name_key(name)] ||= index }
    end

    TARGET_KEYS = %i[sqref columns rows except_rows].freeze
    DV_MESSAGE_KEYS = %i[prompt error prompt_title error_title].freeze
    private_constant :TARGET_KEYS, :DV_MESSAGE_KEYS

    # Returns the range that a rule is given as its first argument or as +sqref:+. Two that differ warn.
    #
    # @api private
    #: (untyped sqref, Hash[Symbol, untyped] opts, String context) -> untyped
    def self.chosen_sqref(sqref, opts, context)
      warn_unwritten_keyword(:sqref, "the first argument, #{sqref.inspect}, or sqref: alone", context) if sqref && opts[:sqref] && opts[:sqref] != sqref
      opts[:sqref] || sqref
    end

    # Returns the references of a rule given by +sqref+ or by the +columns+, +rows+, and +except_rows+
    # options, split so that each holds at most {MAX_REFS_PER_VALIDATION} ranges.
    #
    # @api private
    #: ((String | Symbol)? sqref, Hash[Symbol, untyped] opts, String context) -> Array[String]
    def self.target_sqrefs(sqref, opts, context)
      sqref = chosen_sqref(sqref, opts, context)
      %i[columns rows except_rows].each { |key| warn_unwritten_keyword(key, "either the range #{sqref} or columns:, rows:, and except_rows:", context) if opts[key] } if sqref
      sqrefs = if sqref
                 sqref!(sqref, context: context).split.each_slice(MAX_REFS_PER_VALIDATION).map { |refs| refs.join(" ") }
               elsif opts.key?(:columns) || opts.key?(:rows)
                 warn_whole_rows(context) if opts[:columns].nil?
                 col_runs = compress_runs(normalize_column_indices(opts[:columns] || 0))
                 covered_rows = compress_runs(row_runs(opts[:rows] || (0..), "#{context} rows"))
                 except_rows = row_runs(opts[:except_rows], "#{context} except_rows")
                 chunked_sqrefs(col_runs, covered_rows.flat_map { |first, last| complement_runs(except_rows, first, last) })
               else
                 []
               end
      raise ArgumentError, "#{context} sqref or coordinates (columns/rows) must be provided" if sqrefs.empty?

      sqrefs
    end

    # Warns for rows that are given without columns.
    #
    # @api private
    #: (String context) -> void
    def self.warn_whole_rows(context)
      Deprecation.warn("rows: of #{context} without columns: means the cells of column A. It will mean whole rows in version 0.4.0, as columns: alone means whole columns; give columns: 0 for column A.", uplevel: nil)
    end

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
      cell_comments: :cell_comments,
      cell_errors: :cell_errors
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
      display_empty_cells_as: :display_empty_cells_as,
      min_axis_type: :sparkline_axis_type,
      max_axis_type: :sparkline_axis_type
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
      cat_axis_minor_time_unit: :chart_time_unit,
      title_line_dash: :line_dash,
      cat_axis_title_line_dash: :line_dash,
      val_axis_title_line_dash: :line_dash,
      sec_val_axis_title_line_dash: :line_dash,
      cat_axis_line_dash: :line_dash,
      val_axis_line_dash: :line_dash,
      sec_val_axis_line_dash: :line_dash,
      plot_area_line_dash: :line_dash,
      chart_line_dash: :line_dash
    }.freeze
    # The line of a part of a chart: its title, an axis, the gridlines, a wall, and so on.
    CHART_LINE_ENUMS = { line_dash: :line_dash }.freeze
    CHART_LAYOUT_ENUMS = {
      target: :chart_layout_target,
      x_mode: :chart_layout_mode,
      y_mode: :chart_layout_mode,
      w_mode: :chart_layout_mode,
      h_mode: :chart_layout_mode
    }.freeze
    CHART_LEGEND_ENUMS = { position: :chart_legend_position, layout: CHART_LAYOUT_ENUMS, **CHART_LINE_ENUMS }.freeze
    CHART_DATA_LABELS_ENUMS = {
      position: :chart_data_label_position,
      labels: { position: :chart_data_label_position, layout: CHART_LAYOUT_ENUMS, **CHART_LINE_ENUMS }.freeze,
      leader_lines: CHART_LINE_ENUMS,
      **CHART_LINE_ENUMS
    }.freeze
    CHART_DISP_UNITS_ENUMS = { nil => :chart_built_in_unit, built_in_unit: :chart_built_in_unit, label: CHART_LINE_ENUMS }.freeze
    CHART_AXIS_ENUMS = {
      pos: "unknown keyword: :pos for chart axis; use :position",
      disp_units: CHART_DISP_UNITS_ENUMS,
      title: CHART_LINE_ENUMS,
      major_gridlines: CHART_LINE_ENUMS,
      minor_gridlines: CHART_LINE_ENUMS,
      **CHART_LINE_ENUMS,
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
    CHART_TRENDLINE_ENUMS = {
      type: :chart_trendline_type, label: { layout: CHART_LAYOUT_ENUMS, **CHART_LINE_ENUMS }.freeze, **CHART_LINE_ENUMS
    }.freeze
    CHART_ERROR_BAR_ENUMS = {
      direction: :chart_error_direction,
      bar_type: :chart_error_bar_type,
      val_type: :chart_error_value_type,
      **CHART_LINE_ENUMS
    }.freeze
    CHART_MARKER_ENUMS = { symbol: :chart_marker_style }.freeze
    CHART_SERIES_MARKER_ENUMS = { **CHART_MARKER_ENUMS, line_dash: :line_dash }.freeze
    CHART_SERIES_ENUMS = {
      cat_ref: "unknown keyword: :cat_ref for chart series; use :categories",
      val_ref: "unknown keyword: :val_ref for chart series; use :values",
      type: :chart_type,
      chart_type: :chart_type,
      grouping: :chart_grouping,
      shape: :chart_bar_shape,
      marker_symbol: :chart_marker_style,
      marker_line_dash: :line_dash,
      line_cap: :line_cap,
      line_join: :line_join,
      **CHART_LINE_ENUMS,
      marker: CHART_SERIES_MARKER_ENUMS,
      data_labels: CHART_DATA_LABELS_ENUMS,
      data_points: { marker: CHART_SERIES_MARKER_ENUMS, marker_symbol: :chart_marker_style, marker_line_dash: :line_dash, **CHART_LINE_ENUMS }.freeze,
      trendline: CHART_TRENDLINE_ENUMS,
      trendlines: CHART_TRENDLINE_ENUMS,
      error_bars: CHART_ERROR_BAR_ENUMS,
      error_bars_list: CHART_ERROR_BAR_ENUMS
    }.freeze
    CHART_OPTION_ENUMS = {
      **CHART_ENUMS,
      legend: CHART_LEGEND_ENUMS,
      data_labels: CHART_DATA_LABELS_ENUMS,
      val_axis_disp_units: CHART_DISP_UNITS_ENUMS,
      sec_val_axis_disp_units: CHART_DISP_UNITS_ENUMS,
      category_axis: CHART_AXIS_ENUMS,
      value_axis: CHART_AXIS_ENUMS,
      secondary_value_axis: CHART_AXIS_ENUMS,
      secondary_axis: CHART_AXIS_ENUMS,
      series_axis: CHART_AXIS_ENUMS,
      cat_axis_title: CHART_LINE_ENUMS,
      val_axis_title: CHART_LINE_ENUMS,
      sec_val_axis_title: CHART_LINE_ENUMS,
      cat_axis_major_gridlines: CHART_LINE_ENUMS,
      cat_axis_minor_gridlines: CHART_LINE_ENUMS,
      val_axis_major_gridlines: CHART_LINE_ENUMS,
      val_axis_minor_gridlines: CHART_LINE_ENUMS,
      sec_val_axis_major_gridlines: CHART_LINE_ENUMS,
      sec_val_axis_minor_gridlines: CHART_LINE_ENUMS,
      plot_area_layout: CHART_LAYOUT_ENUMS,
      plot_area: { layout: CHART_LAYOUT_ENUMS, **CHART_LINE_ENUMS }.freeze,
      chart_space: CHART_LINE_ENUMS,
      title_layout: CHART_LAYOUT_ENUMS,
      title: { layout: CHART_LAYOUT_ENUMS, **CHART_LINE_ENUMS }.freeze,
      print_settings: { page_setup: { orientation: :orientation }.freeze }.freeze,
      pivot_fmts: { marker: CHART_MARKER_ENUMS, **CHART_LINE_ENUMS }.freeze,
      band_fmts: CHART_LINE_ENUMS,
      data_table: CHART_LINE_ENUMS,
      floor: CHART_LINE_ENUMS,
      side_wall: CHART_LINE_ENUMS,
      back_wall: CHART_LINE_ENUMS,
      drop_lines: CHART_LINE_ENUMS,
      hi_low_lines: CHART_LINE_ENUMS,
      ser_lines: CHART_LINE_ENUMS,
      up_down_bars: { up_bars: CHART_LINE_ENUMS, down_bars: CHART_LINE_ENUMS }.freeze,
      series: CHART_SERIES_ENUMS
    }.freeze
    # The line options of a shape, as far as the writer writes each: those of the outline, with
    # the preset dash where no custom dash replaces it, those of the fonts of the paragraph made
    # of text:, and those of the fonts of an entry of text_paragraphs:, whose font: is written
    # where the entry has no runs:.
    SHAPE_LINE_END_ENUMS = { type: :line_end_type, w: :line_end_size, len: :line_end_size }.freeze
    SHAPE_CUSTOM_DASH_LINE_ENUMS = {
      line_cap: :line_cap, line_align: :line_alignment, line_compound: :line_compound, line_join: :line_join,
      head_end: SHAPE_LINE_END_ENUMS, tail_end: SHAPE_LINE_END_ENUMS
    }.freeze
    SHAPE_LINE_ENUMS = { **SHAPE_CUSTOM_DASH_LINE_ENUMS, line_dash: :line_dash }.freeze
    SHAPE_FONT_LINE_ENUMS = { line_cap: :line_cap, line_dash: :line_dash, line_join: :line_join }.freeze
    SHAPE_TEXT_LINE_ENUMS = {
      text_font: SHAPE_FONT_LINE_ENUMS, text_def_rpr: SHAPE_FONT_LINE_ENUMS, text_end_para_rpr: SHAPE_FONT_LINE_ENUMS
    }.freeze
    SHAPE_RUNS_LINE_ENUMS = {
      runs: { font: SHAPE_FONT_LINE_ENUMS }.freeze, def_rpr: SHAPE_FONT_LINE_ENUMS, end_para_rpr: SHAPE_FONT_LINE_ENUMS
    }.freeze
    SHAPE_PARAGRAPH_LINE_ENUMS = {
      font: SHAPE_FONT_LINE_ENUMS, def_rpr: SHAPE_FONT_LINE_ENUMS, end_para_rpr: SHAPE_FONT_LINE_ENUMS
    }.freeze
    # The enumerations of the line options. These options wrote the value they were given until
    # they had an enumeration, so an OOXML token is still taken for them until 0.4.0, and warns.
    LINE_ENUM_CATEGORIES = %i[line_cap line_compound line_alignment line_dash line_join line_end_type line_end_size].freeze
    private_constant :DATA_VALIDATION_ENUMS, :CONDITIONAL_FORMAT_ENUMS, :FONT_FILL_STYLE_ENUMS,
                     :CHART_LINE_ENUMS, :CHART_LAYOUT_ENUMS, :CHART_LEGEND_ENUMS, :CHART_DATA_LABELS_ENUMS, :CHART_DISP_UNITS_ENUMS,
                     :CHART_AXIS_ENUMS, :CHART_TRENDLINE_ENUMS, :CHART_ERROR_BAR_ENUMS, :CHART_MARKER_ENUMS,
                     :CHART_SERIES_ENUMS, :CHART_OPTION_ENUMS, :SHAPE_LINE_END_ENUMS, :SHAPE_CUSTOM_DASH_LINE_ENUMS,
                     :SHAPE_LINE_ENUMS, :SHAPE_FONT_LINE_ENUMS, :SHAPE_TEXT_LINE_ENUMS, :SHAPE_RUNS_LINE_ENUMS,
                     :SHAPE_PARAGRAPH_LINE_ENUMS, :LINE_ENUM_CATEGORIES

    # Raises ArgumentError unless the values in +value+ that +enums+ names are canonical Symbols.
    # A line option also takes an OOXML token, as {validate_line_value!} describes.
    #
    # +enums+ maps an option to its {Elements::Enums} category, to the table of a nested Hash or
    # Array of Hashes, or to the error message for an option that is not accepted. A +nil+ key gives
    # the category for a value that is not a Hash.
    #
    # @api private
    #: (untyped value, untyped enums, ?untyped name) -> untyped
    def self.validate_nested_enums!(value, enums, name = nil)
      each_nested_enum(value, enums, name) do |category, item, key, holder|
        if LINE_ENUM_CATEGORIES.include?(category)
          validate_line_value!(category, item, line_option_name(key, holder))
        else
          Elements::Enums.normalize_input!(category, item, name: key)
        end
      end
      value
    end

    # Yields the {Elements::Enums} category, the value, and the name of each option in +value+
    # that +enums+ names, with the name of the option whose Hash holds it, and raises
    # ArgumentError for an option that +enums+ does not accept.
    #
    # @api private
    #: (untyped value, untyped enums, ?untyped name, ?untyped holder) { (Symbol, untyped, untyped, untyped) -> void } -> void
    def self.each_nested_enum(value, enums, name = nil, holder = nil, &)
      case enums
      when Symbol then yield enums, value, name, holder
      when String then raise ArgumentError, enums
      when Hash
        case value
        when Hash then value.each { |key, item| each_nested_enum(item, enums[key], key, name, &) }
        when Array then value.each { |item| each_nested_enum(item, enums, name, holder, &) }
        else each_nested_enum(value, enums[nil], name, holder, &)
        end
      end
    end

    # The name of a line option in messages: +line_dash+, or +head_end w+ for an option in a Hash.
    #
    # @api private
    #: (untyped name, untyped holder) -> String
    def self.line_option_name(name, holder)
      [holder, name].compact.join(" ")
    end

    # Raises ArgumentError for a line option that is neither a canonical Symbol of +category+ nor
    # one of its OOXML tokens, which is what the writer wrote into the file as it was given. A line
    # join is an element, and a value that names none was left out of the file, so it is not
    # rejected. nil and false stand for an option that is not given.
    #
    # @api private
    #: (Symbol category, untyped value, untyped name) -> void
    def self.validate_line_value!(category, value, name)
      Elements::Enums.to_xml!(category, value, name: name) if value && !category.equal?(:line_join)
    end

    # Warns for each line option in +value+ that +enums+ names and that 0.4.0 rejects: an OOXML
    # token given in place of the canonical Symbol, and a line join that names no join. +value+
    # has passed {validate_nested_enums!}.
    #
    # @api private
    #: (untyped value, untyped enums) -> void
    def self.warn_line_tokens(value, enums)
      each_nested_enum(value, enums) do |category, item, key, holder|
        next unless item && LINE_ENUM_CATEGORIES.include?(category)

        canonical = Elements::Enums.from_xml(category, item)
        symbols = Elements::Enums.symbols_for(category)
        option = "#{line_option_name(key, holder)}: #{item.inspect}"
        if !symbols.include?(canonical)
          Deprecation.warn("#{option} is not one of #{symbols.map(&:inspect).join(", ")} and is not written. " \
                           "It will be rejected in version 0.4.0.", uplevel: nil)
        elsif !canonical.equal?(item)
          Deprecation.warn("#{option} is deprecated; use #{canonical.inspect}. It will be rejected in version 0.4.0.", uplevel: nil)
        end
      end
    end

    CFVO_ENUMS = { cfvo: { type: :cfvo_type }.freeze, thresholds: { type: :cfvo_type }.freeze }.freeze
    # The options that hold an enumeration value, by the part of a sheet that takes them, for
    # {warn_renamed_values}.
    RENAMED_VALUE_ENUMS = {
      chart: CHART_OPTION_ENUMS,
      table_columns: { totals_row_function: :totals_row_function }.freeze,
      pivot_data_fields: { subtotal: :data_consolidate_function }.freeze,
      conditional_format: { color_scale: CFVO_ENUMS, data_bar: CFVO_ENUMS, icon_set: CFVO_ENUMS }.freeze
    }.freeze
    # The attributes of value objects that hold an enumeration value, by the name of their class, for {enum_problems}.
    OBJECT_ENUMS = {
      WorkbookProperties: { update_links: :update_links }.freeze,
      PageSetup: PAGE_SETUP_ENUMS,
      SheetView: SHEET_VIEW_ENUMS,
      FreezePane: PANE_ENUMS,
      SplitPane: PANE_ENUMS,
      Selection: { pane: :pane }.freeze,
      PhoneticProperties: { type: :phonetic_type, alignment: :phonetic_alignment }.freeze,
      SortState: { sort_method: :sort_method }.freeze,
      SortCondition: { sort_by: :sort_by, icon_set: :cf_icon_set }.freeze,
      FilterColumn: {
        custom_filters: { operator: :filter_operator }.freeze, dynamic_filter: { type: :dynamic_filter_type }.freeze,
        icon_filter: { icon_set: :cf_icon_set }.freeze, calendar_type: :calendar_type, date_group_items: { date_time_grouping: :date_time_grouping }.freeze
      }.freeze,
      DataValidation: DATA_VALIDATION_ENUMS,
      ConditionalFormat: {
        **CONDITIONAL_FORMAT_ENUMS, color_scale: CFVO_ENUMS, data_bar: CFVO_ENUMS, icon_set: { **CFVO_ENUMS, icon_set: :cf_icon_set }.freeze
      }.freeze,
      TableColumn: { totals_row_function: :totals_row_function }.freeze,
      SparklineGroup: SPARKLINE_GROUP_ENUMS,
      Chart: CHART_OPTION_ENUMS,
      ChartLegend: CHART_LEGEND_ENUMS,
      ChartLayout: CHART_LAYOUT_ENUMS,
      Shape: { preset: :shape_preset, edit_as: :edit_as, **SHAPE_LINE_ENUMS }.freeze,
      Image: { edit_as: :edit_as }.freeze,
      PivotDataField: { subtotal: :data_consolidate_function, show_data_as: :show_data_as }.freeze,
      HeaderFooterImage: { position: :header_footer_position }.freeze,
      Font: { underline: :underline, scheme: :font_scheme, vertical_align: :vertical_align_run }.freeze,
      GradientFill: { type: :gradient_type }.freeze,
      Fill: { pattern_type: :pattern_type }.freeze,
      BorderSide: { style: :border_style }.freeze,
      Alignment: { horizontal: :horizontal_alignment, vertical: :vertical_alignment }.freeze
    }.freeze
    private_constant :CFVO_ENUMS, :RENAMED_VALUE_ENUMS, :OBJECT_ENUMS

    # Returns one message for each enumeration value in a value object, or in those that it or a
    # list holds, that is neither a Symbol nor the OOXML text of its enumeration. Such a value
    # is written as it is, and Excel does not open the file.
    #
    # @param item [Object]
    # @return [Array<String>]
    # @api private
    #: (untyped item) -> Array[String]
    def self.enum_problems(item)
      return item.flat_map { |entry| enum_problems(entry) } if item.is_a?(Array)
      return enum_problems(item.values) if item.is_a?(Hash)
      return [] unless item.is_a?(Elements::ValueObject)

      problems = [] #: Array[String]
      begin
        each_nested_enum(item.to_h, OBJECT_ENUMS[item.class.name.to_s.delete_prefix("Xlsxrb::Elements::").to_sym]) do |category, value, name, holder|
          # nil and false stand for a value that is not given, and true for the default of an underline.
          next if [nil, false, true].include?(value)

          validate_nested_enums!({ name => Elements::Enums.from_xml(category, value) }, { name => category }, holder)
        rescue ArgumentError => e
          problems << e.message
        end
      rescue ArgumentError => e # an option that a chart does not have
        problems << e.message
      end
      # The Hash of a value object holds its parts as Hashes, so they are taken from the attributes.
      parts = item.class.const_get(:VALUE_IVARS).each_value.map { |ivar| item.instance_variable_get(ivar) }
      (problems + enum_problems(parts)).uniq
    end

    # Warns for each enumeration value in +value+ that 0.4.0 renames, as
    # {Elements::Enums.warn_renamed} describes, and returns +value+. +part+ names what +value+ is:
    # the options of a +:chart+ or of a +:conditional_format+, the +:table_columns+ of a table, or
    # the +:pivot_data_fields+ of a pivot table. The builders call this with what their caller gave;
    # what a workbook holds is written without a warning.
    #
    # @api private
    #: (Symbol part, untyped value) -> untyped
    def self.warn_renamed_values(part, value)
      each_nested_enum(value, RENAMED_VALUE_ENUMS.fetch(part)) do |category, item, key, holder|
        Elements::Enums.warn_renamed(category, item, name: line_option_name(key, holder))
      end
      value
    end

    # Returns the rules of a conditional format as {normalize_conditional_format} does, and warns
    # for the values that 0.4.0 renames, in the keywords and in what the block sets.
    #
    # @api private
    #: ((String | Symbol)? sqref, Hash[Symbol, untyped] opts) ?{ (ConditionalFormatBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.conditional_format_rules(sqref, opts, &block)
      given = opts
      configure = block && lambda do |builder|
        block.call(builder)
        given = builder.to_h
      end
      rules = normalize_conditional_format(sqref, **opts, &configure)
      # What a workbook holds has the values under the old names.
      warn_renamed_values(:conditional_format, given.reject { |_, part| held_visual_rule?(part) })
      rules
    end

    # Returns +value+ with the DrawingML colors that +contexts+ names converted by {normalize_drawing_color!}.
    #
    # +contexts+ maps an option to the text that names it in error messages, or to the table of a
    # nested Hash or Array of Hashes.
    #
    # @api private
    #: (untyped value, untyped contexts) -> untyped
    def self.normalize_drawing_colors(value, contexts)
      case contexts
      when String then normalize_drawing_color!(value, context: contexts)
      when Hash
        case value
        when Hash then value.to_h { |key, item| [key, normalize_drawing_colors(item, contexts[key])] }
        when Array then value.map { |item| normalize_drawing_colors(item, contexts) }
        else value
        end
      else value
      end
    end

    SHAPE_COLORS = {
      fill_color: "shape fill_color",
      line_color: "shape line_color",
      gradient_fill: { stops: { color: "shape gradient_fill stop color" }.freeze }.freeze,
      pattern_fill: { fg_color: "shape pattern_fill fg_color", bg_color: "shape pattern_fill bg_color" }.freeze,
      text_font: {
        color: "shape text_font color",
        line_color: "shape text_font line_color",
        highlight: "shape text_font highlight"
      }.freeze,
      outer_shadow: { color: "shape outer_shadow color" }.freeze,
      inner_shadow: { color: "shape inner_shadow color" }.freeze,
      glow: { color: "shape glow color" }.freeze
    }.freeze
    CHART_SERIES_COLORS = {
      fill_color: "chart series fill_color",
      line_color: "chart series line_color",
      marker_fill: "chart series marker_fill",
      marker_line_color: "chart series marker_line_color",
      data_points: { fill_color: "chart data_point fill_color" }.freeze
    }.freeze
    CHART_COLOR_KEYS = %i[
      title_fill_color title_line_color cat_axis_fill cat_axis_line_color val_axis_fill val_axis_line_color
      cat_axis_title_fill cat_axis_title_line_color val_axis_title_fill val_axis_title_line_color
    ].freeze
    CHART_BOX_KEYS = %i[
      title legend category_axis value_axis secondary_value_axis secondary_axis series_axis plot_area chart_space
    ].freeze
    private_constant :SHAPE_COLORS, :CHART_SERIES_COLORS, :CHART_COLOR_KEYS, :CHART_BOX_KEYS

    # Validates nested chart layout enums in-place/shallowly.
    #
    # @api private
    #: (untyped layout) -> untyped
    def self.validate_chart_layout!(layout)
      validate_nested_enums!(layout, CHART_LAYOUT_ENUMS)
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

        argb.delete_prefix("FF")
      when /\A#\h{3}\z/
        color.delete_prefix("#").chars.map { |digit| digit * 2 }.join.upcase
      when /\A#?\h{6}(\h{2})?\z/
        opaque_rgb!(color.delete_prefix("#"), color, context)
      when String
        raise ArgumentError, "Invalid #{context} color: #{color.inspect} (expected #RGB, 6-digit RGB, or FF-prefixed 8-digit ARGB hex String or named color Symbol)"
      when Elements::Color
        raise ArgumentError, "Invalid #{context} color: #{color.inspect} (DrawingML srgbClr requires rgb)" unless color.rgb

        opaque_rgb!(color.rgb, color, context)
      when Hash
        return color if color.key?(:scheme)

        rgb = color.fetch(:rgb) { raise ArgumentError, "Invalid #{context} color: #{color}" }
        normalize_drawing_color!(rgb, context: context)
      else
        raise ArgumentError, "Invalid #{context} color: #{color.inspect}"
      end
    end

    # Returns the 6 uppercase RGB digits of +hex+, which has 6 digits or 8 with an alpha of FF.
    #
    # @api private
    #: (String hex, untyped color, String context) -> String
    def self.opaque_rgb!(hex, color, context)
      hex.upcase[/\A(?:FF)?(\h{6})\z/, 1] ||
        raise(ArgumentError, "Invalid #{context} color: #{color.inspect} (non-FF alpha is not supported in srgbClr; use fill_alpha:/line_alpha: instead)")
    end

    # Normalizes color fields inside a shape options hash in-place.
    #
    # @param opts [Hash]
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_shape_colors!(opts)
      normalize_drawing_colors(opts, SHAPE_COLORS)
    end

    # The numbers of a nested color, line, or fill: the range of each in the unit it is given in,
    # and for an angle that the schema takes from 0 up to a full turn, the 60,000ths of a degree
    # in a turn, so that -90 is written as 270. Where the plan for 0.4.0 names no range, the range
    # is that of the schema type: a percentage is an xsd:int of thousandths of a percent, an angle
    # an xsd:int of 60,000ths of a degree.
    MAX_PERCENT = 2_147_483.647
    MAX_DEGREES = 35_791.394
    LINE_WIDTH = [(0..1584), :points].freeze
    FIXED_PERCENT = [(0..100), :percent].freeze
    SIGNED_FIXED_PERCENT = [(-100..100), :percent].freeze
    POSITIVE_PERCENT = [(0..MAX_PERCENT), :percent].freeze
    ANY_PERCENT = [(-MAX_PERCENT..MAX_PERCENT), :percent].freeze
    MITER_LIMIT = [(0..10_000), :percent].freeze
    TURN = [(-360..360), :degrees, 21_600_000].freeze
    ANY_DEGREES = [(-MAX_DEGREES..MAX_DEGREES), :degrees].freeze
    # The color transforms whose value is not a percentage of any size, by OOXML token.
    COLOR_TRANSFORM_NUMBERS = {
      "tint" => FIXED_PERCENT, "shade" => FIXED_PERCENT, "alpha" => FIXED_PERCENT, "alphaOff" => SIGNED_FIXED_PERCENT,
      "alphaMod" => POSITIVE_PERCENT, "hueMod" => POSITIVE_PERCENT, "hue" => TURN, "hueOff" => ANY_DEGREES
    }.freeze
    DRAWING_COLOR_KEYS = %i[rgb scheme alpha transforms].freeze
    DRAWING_COLOR_TRANSFORM_KEYS = %i[type value].freeze
    DRAWING_LINE_KEYS = %i[none color width dash custom_dash cap compound alignment join miter_limit head_end tail_end].freeze
    DRAWING_LINE_ENUMS = { dash: :line_dash, cap: :line_cap, compound: :line_compound, alignment: :line_alignment, join: :line_join }.freeze
    # The keys of a line end and of a dash stop, each with the key the writer reads.
    DRAWING_LINE_END_NAMES = { type: :type, width: :w, length: :len }.freeze
    DRAWING_LINE_END_ENUMS = { type: :line_end_type, width: :line_end_size, length: :line_end_size }.freeze
    DRAWING_DASH_STOP_NAMES = { dash: :d, space: :sp }.freeze
    DRAWING_FILL_KEYS = %i[color none gradient pattern].freeze
    DRAWING_GRADIENT_KEYS = %i[stops angle scaled path flip rotate_with_shape tile_rect].freeze
    DRAWING_GRADIENT_STOP_KEYS = %i[position color].freeze
    DRAWING_GRADIENT_ENUMS = { path: :gradient_path, flip: :tile_flip }.freeze
    DRAWING_GRADIENT_FLAGS = { scaled: :scaled, rotate_with_shape: :rot_with_shape }.freeze
    DRAWING_RECT_NAMES = { left: :l, top: :t, right: :r, bottom: :b }.freeze
    DRAWING_PATTERN_KEYS = %i[preset foreground_color background_color].freeze
    DRAWING_PATTERN_COLORS = { foreground_color: :fg_color, background_color: :bg_color }.freeze
    # The names these keys have outside a nested Hash or had before 0.3.4, each with the key to use.
    DRAWING_COLOR_TRANSFORM_ALIASES = { val: :value }.freeze
    DRAWING_LINE_ALIASES = {
      no_line: :none, line_color: :color, line_width: :width, line_dash: :dash, line_custom_dash: :custom_dash,
      line_cap: :cap, line_compound: :compound, line_align: :alignment, align: :alignment, line_join: :join,
      line_miter_limit: :miter_limit
    }.freeze
    DRAWING_LINE_END_ALIASES = { w: :width, len: :length }.freeze
    DRAWING_DASH_STOP_ALIASES = { d: :dash, sp: :space }.freeze
    DRAWING_FILL_ALIASES = { fill_color: :color, no_fill: :none, gradient_fill: :gradient, pattern_fill: :pattern }.freeze
    DRAWING_GRADIENT_ALIASES = { rot_with_shape: :rotate_with_shape }.freeze
    DRAWING_GRADIENT_STOP_ALIASES = { pos: :position }.freeze
    DRAWING_RECT_ALIASES = DRAWING_RECT_NAMES.invert.freeze
    DRAWING_PATTERN_ALIASES = { fg_color: :foreground_color, bg_color: :background_color }.freeze
    private_constant :MAX_PERCENT, :MAX_DEGREES, :COLOR_TRANSFORM_NUMBERS,
                     :DRAWING_COLOR_KEYS, :DRAWING_COLOR_TRANSFORM_KEYS, :DRAWING_LINE_KEYS, :DRAWING_LINE_ENUMS,
                     :DRAWING_LINE_END_NAMES, :DRAWING_LINE_END_ENUMS, :DRAWING_DASH_STOP_NAMES, :DRAWING_FILL_KEYS,
                     :DRAWING_GRADIENT_KEYS, :DRAWING_GRADIENT_STOP_KEYS, :DRAWING_GRADIENT_ENUMS,
                     :DRAWING_GRADIENT_FLAGS, :DRAWING_RECT_NAMES, :DRAWING_PATTERN_KEYS,
                     :DRAWING_PATTERN_COLORS, :DRAWING_COLOR_TRANSFORM_ALIASES, :DRAWING_LINE_ALIASES,
                     :DRAWING_LINE_END_ALIASES, :DRAWING_DASH_STOP_ALIASES, :DRAWING_FILL_ALIASES,
                     :DRAWING_GRADIENT_ALIASES, :DRAWING_GRADIENT_STOP_ALIASES, :DRAWING_RECT_ALIASES,
                     :DRAWING_PATTERN_ALIASES

    # Checks the nested +line:+ of a part of a drawing or a chart and returns it in the units and
    # tokens of DrawingML, which the writers take.
    #
    # +value+ is an {Elements::DrawingLine} or a Hash of +none:+ (true, with no other key), +color:+ (see {drawing_color}),
    # +width:+ (points, 0 to 1584), +dash:+, +cap:+, +compound:+, +alignment:+, +join:+ (the
    # canonical Symbols of the line enumerations), +custom_dash:+ (an Array of
    # <tt>{ dash:, space: }</tt> in percent of the line width, not with +dash:+), +miter_limit:+
    # (percent, 0 to 10000, with <tt>join: :miter</tt> only), and +head_end:+ and +tail_end:+
    # (<tt>{ type:, width:, length: }</tt>). A key that is nil is a key that is not given.
    #
    # The result holds a key for each key given: <tt>{ none: true }</tt>, or +color:+ as
    # {drawing_color} returns it, +width:+ in EMU with +width_points:+ as it was given (for a
    # part whose writer takes points), +dash:+, +cap:+, +compound:+, +alignment:+, and +join:+ as
    # OOXML tokens, +custom_dash:+ as an Array of <tt>{ d:, sp: }</tt> in thousandths of a
    # percent, +miter_limit:+ in thousandths of a percent, and +head_end:+ and +tail_end:+ as
    # <tt>{ type:, w:, len: }</tt> with OOXML tokens.
    #
    # @param value [Hash] The value of the keyword.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the Hash, for messages:
    #   <tt>[:line]</tt>, <tt>[:plot_area, :line]</tt>, or <tt>[[:series], :line]</tt> for a key
    #   of each Hash in an Array.
    # @param context [String] What takes the keyword, for messages: "image", "shape", "chart".
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +value+ is not a Hash, has an unknown key, a value of the wrong
    #   kind, a number outside its range, or two keys that cannot both be written. The message
    #   names the key by its path, as in <tt>image line: { width: }</tt>.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.drawing_line(value, path, context)
      label = drawing_label(path, context)
      line = drawing_hash(value, DRAWING_LINE_KEYS, path, context, DRAWING_LINE_ALIASES)
      if drawing_flag(line.delete(:none), [*path, :none], context)
        raise ArgumentError, "#{label} takes none: true or other keys, not both" unless line.empty?

        return { none: true }
      end
      raise ArgumentError, "#{label} takes dash: or custom_dash:, not both" if line.key?(:dash) && line.key?(:custom_dash)

      neutral = line.to_h { |key, item| [key, drawing_line_value(key, item, path, context)] }
      raise ArgumentError, "#{label} takes miter_limit: with join: :miter only" if line.key?(:miter_limit) && !line[:join].equal?(:miter)

      neutral[:width_points] = line.fetch(:width) if line.key?(:width)
      neutral
    end

    # Checks the nested +fill:+ of a part of a drawing or a chart and returns it in the units and
    # tokens of DrawingML, which the writers take.
    #
    # +value+ is an {Elements::DrawingFill} or a Hash of one of +color:+ (see {drawing_color}), +none:+ (true), +gradient:+
    # (<tt>{ stops: [{ position:, color: }], angle:, scaled:, path:, flip:, rotate_with_shape:,
    # tile_rect: { left:, top:, right:, bottom: } }</tt>, with positions and sides in percent and
    # the angle in degrees), and +pattern:+ (<tt>{ preset:, foreground_color:, background_color:
    # }</tt>). <tt>none: false</tt> and a key that is nil are keys that are not given, and a
    # Hash with no key gives an empty result.
    #
    # The result holds the one key given: <tt>{ none: true }</tt>, +color:+ as {drawing_color}
    # returns it, +gradient:+ as <tt>{ stops: [{ pos:, color: }], angle:, scaled:, path:, flip:,
    # rot_with_shape:, tile_rect: { l:, t:, r:, b: } }</tt> with thousandths of a percent,
    # 60,000ths of a degree from 0 up to a full turn, and OOXML tokens, or +pattern:+ as
    # <tt>{ preset:, fg_color:, bg_color: }</tt> with the preset as an OOXML token. Each color
    # inside is as {drawing_color} returns it.
    #
    # @param value [Hash] The value of the keyword.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the Hash, as in {drawing_line}.
    # @param context [String] What takes the keyword, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] As {drawing_line}, and if more than one kind of fill is given.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.drawing_fill(value, path, context)
      fill = drawing_hash(value, DRAWING_FILL_KEYS, path, context, DRAWING_FILL_ALIASES)
      fill.delete(:none) unless drawing_flag(fill[:none], [*path, :none], context)
      if fill.size > 1
        given = fill.keys.map { |key| "#{key}:" }.join(" and ")
        raise ArgumentError, "#{drawing_label(path, context)} takes one of color:, none:, gradient:, and pattern:, not #{given}"
      end

      fill.to_h { |key, item| [key, drawing_fill_value(key, item, [*path, key], context)] }
    end

    # Checks a DrawingML color given in a nested keyword and returns it in the units and tokens
    # of DrawingML.
    #
    # +value+ is a color as {normalize_drawing_color!} takes it outside a Hash (a 6-digit RGB
    # String, <tt>"#RGB"</tt>, a named color Symbol, an opaque {Elements::Color}), an
    # {Elements::DrawingColor}, or a Hash of
    # +rgb:+ (such a color) or +scheme:+ (a canonical Symbol of the scheme colors, such as
    # +:accent1+), with +alpha:+ (percent, 0 to 100) and +transforms:+ (an Array of
    # <tt>{ type:, value: }</tt>, the type a canonical Symbol such as +:luminance_modulation+ and
    # the value in percent, or in degrees for +:hue+ and +:hue_offset+; +:complement+, +:inverse+,
    # +:gray+, +:gamma+, and +:inverse_gamma+ take no value).
    #
    # The result is <tt>{ rgb: "RRGGBB" }</tt> or <tt>{ scheme: "accent1" }</tt> (the OOXML
    # token), with +alpha:+ in thousandths of a percent and +transforms:+ as an Array of
    # <tt>{ type:, val: }</tt> (the type an OOXML token, the value in thousandths of a percent or
    # 60,000ths of a degree, and no +val:+ for a type that takes none) when they are given; an
    # empty +transforms:+ is one that is not given.
    # {held_drawing_color} turns it into what a part holds that keeps the transforms inside the color.
    #
    # @param value [String, Symbol, Elements::Color, Hash] The color.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the color, as in {drawing_line}.
    # @param context [String] What takes the keyword, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +value+ is not such a color.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.drawing_color(value, path, context)
      label = drawing_label(path, context)
      value = drawing_value(value)
      return { rgb: drawing_rgb(value, label) } unless value.is_a?(Hash)

      color = drawing_hash(value, DRAWING_COLOR_KEYS, path, context)
      raise ArgumentError, "#{label} takes one of rgb: and scheme:" unless color.key?(:rgb) ^ color.key?(:scheme)

      neutral = if color.key?(:rgb)
                  { rgb: drawing_rgb(color.fetch(:rgb), label) }
                else
                  { scheme: drawing_enum(:scheme_color, color.fetch(:scheme), [*path, :scheme], context) }
                end
      neutral[:alpha] = drawing_number(color.fetch(:alpha), FIXED_PERCENT, [*path, :alpha], context) if color.key?(:alpha)
      transforms = drawing_color_transforms(color.fetch(:transforms, []), [*path, [:transforms]], context)
      neutral[:transforms] = transforms unless transforms.empty?
      neutral
    end

    # Returns a color that {drawing_color} returned as a part holds it that keeps the transforms
    # inside the color, which is how the writer takes the color of an image line, of a gradient
    # stop, of a pattern, and of a part of a chart: <tt>"RRGGBB"</tt>, or <tt>{ scheme: }</tt>
    # with +transforms:+ when the color has an alpha or transforms, the alpha first as the
    # transform +alpha+.
    #
    # @param color [Hash] A color as {drawing_color} returns it.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the color, for messages.
    # @param context [String] What takes the keyword, for messages.
    # @return [String, Hash{Symbol => Object}]
    # @raise [ArgumentError] If an RGB color has an alpha or transforms, which such a part
    #   cannot hold.
    # @api private
    #: (Hash[Symbol, untyped] color, Array[untyped] path, String context) -> (String | Hash[Symbol, untyped])
    def self.held_drawing_color(color, path, context)
      transforms = color.fetch(:transforms, [])
      transforms = [{ type: "alpha", val: color.fetch(:alpha) }, *transforms] if color.key?(:alpha)
      return color.fetch(:rgb) { { scheme: color.fetch(:scheme) } } if transforms.empty?
      return { scheme: color.fetch(:scheme), transforms: transforms } if color.key?(:scheme)

      raise ArgumentError, "#{drawing_label(path, context)} takes alpha: and transforms: with scheme: only; with rgb: they are not available for #{context} yet"
    end

    # The text that names a key in a message: what takes the keyword, and the path of the key.
    #
    # @api private
    #: (Array[untyped] path, String context) -> String
    def self.drawing_label(path, context)
      "#{context} #{key_path(path)}"
    end

    # Returns the keys of +path+ as they are written in a call: <tt>line: { width: }</tt> for
    # <tt>[:line, :width]</tt>, and <tt>fill: { gradient: { stops: [{ position: }] } }</tt> for
    # <tt>[:fill, :gradient, [:stops], :position]</tt>, where an Array marks a key that holds an
    # Array of Hashes.
    #
    # @api private
    #: (Array[untyped] path) -> String
    def self.key_path(path)
      path.reverse_each.reduce("") do |inner, key|
        name = Array(key).first
        next "#{name}:" if inner.empty?

        key.instance_of?(Array) ? "#{name}: [{ #{inner} }]" : "#{name}: { #{inner} }"
      end
    end

    # The text that names a key in front of its value in a message. A key at the top level
    # ends with its colon, which the message gives.
    #
    # @api private
    #: (Array[untyped] path, String context) -> String
    def self.drawing_subject(path, context)
      drawing_label(path, context).delete_suffix(":")
    end

    # Returns a value object of a part of a drawing, such as a color, a line, or a font, as the
    # Hash of its nested keyword, and any other value as it is.
    #
    # @api private
    #: (untyped value) -> untyped
    def self.drawing_value(value)
      case value
      when Elements::DrawingColor, Elements::DrawingLine, Elements::DrawingFill, Elements::DrawingGradient, Elements::DrawingPattern,
           Elements::DrawingEffects, Elements::DrawingOuterShadow, Elements::DrawingInnerShadow, Elements::DrawingGlow, Elements::DrawingSoftEdge,
           Elements::DrawingReflection, Elements::DrawingBlur, Elements::DrawingFont, Elements::DrawingParagraph, Elements::DrawingSpacing,
           Elements::DrawingTabStop, Elements::DrawingBullet, Elements::DrawingTextBody, Elements::DrawingInsets, Elements::DrawingTextWarp,
           Elements::DrawingAutofit, Elements::DrawingTextParagraph, Elements::DrawingTextRun
        value.to_h
      else value
      end
    end

    # Returns the Hash +value+ without the keys that are nil. A value object of a part of a
    # drawing is taken as the Hash of its nested keyword.
    #
    # @raise [ArgumentError] If +value+ is not a Hash or has a key that is not in +keys+.
    # @api private
    #: (untyped value, Array[Symbol] keys, Array[untyped] path, String context, ?Hash[Symbol?, Symbol] aliases) -> Hash[Symbol, untyped]
    def self.drawing_hash(value, keys, path, context, aliases = {})
      label = drawing_label(path, context)
      value = drawing_value(value)
      raise ArgumentError, "Invalid #{label} #{value.inspect} (expected a Hash)" unless value.is_a?(Hash)

      validate_allowed_keywords(value, allowed: keys, context: label, aliases: aliases).compact
    end

    # Returns the value of +key+ in +hash+, which the Hash at +path+ has to give.
    #
    # @raise [ArgumentError] If +hash+ has no such key.
    # @api private
    #: (Hash[Symbol, untyped] hash, Symbol key, Array[untyped] path, String context) -> untyped
    def self.drawing_fetch(hash, key, path, context)
      hash.fetch(key) { raise ArgumentError, "Missing #{drawing_label([*path, key], context)}" }
    end

    # Returns +value+, which is true, false, or nil.
    #
    # @raise [ArgumentError] If +value+ is anything else.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> bool?
    def self.drawing_flag(value, path, context)
      return value if [true, false, nil].include?(value)

      raise ArgumentError, "Invalid #{drawing_subject(path, context)}: #{value.inspect} (expected true or false)"
    end

    # Returns +value+, which is an Array.
    #
    # @raise [ArgumentError] If +value+ is anything else.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Array[untyped]
    def self.drawing_list(value, path, context)
      return value if value.is_a?(Array)

      raise ArgumentError, "Invalid #{drawing_subject(path, context)}: #{value.inspect} (expected an Array of Hashes)"
    end

    # Returns the number +value+, given in points, percent, or degrees, as the Integer that
    # DrawingML stores. +spec+ is the range of the number, its unit, and for an angle that is
    # written from 0 up to a full turn, the size of a turn.
    #
    # @raise [ArgumentError] If +value+ is not an Integer or a Float inside the range.
    # @api private
    #: (untyped value, Array[untyped] spec, Array[untyped] path, String context) -> Integer
    def self.drawing_number(value, spec, path, context)
      range, unit, turn = spec
      # From Ruby 4.1 a Range of Floats raises for NaN, which number? leaves out.
      valid = Elements::AttributeTypes.number?(value) && range.cover?(value)
      raise ArgumentError, "Invalid #{drawing_subject(path, context)}: #{value.inspect} (expected a number from #{range.begin} to #{range.end}, in #{unit})" unless valid

      Elements::DrawingUnits.to_ooxml(value, unit, turn)
    end

    # Returns the OOXML token of +value+, a canonical Symbol of +category+, and nil for nil.
    #
    # @raise [ArgumentError] If +value+ is anything else.
    # @api private
    #: (Symbol category, untyped value, Array[untyped] path, String context) -> String?
    def self.drawing_enum(category, value, path, context)
      Elements::Enums.to_xml(category, Elements::Enums.normalize_input!(category, value, name: drawing_subject(path, context)))
    end

    # Returns the 6 RGB digits of a color given outside a Hash, or as the +rgb:+ of one.
    #
    # @raise [ArgumentError] If +value+ is not such a color.
    # @api private
    #: (untyped value, String label) -> String
    def self.drawing_rgb(value, label)
      rgb = begin
        normalize_drawing_color!(value) unless value.is_a?(Hash)
      rescue ArgumentError
        nil
      end
      rgb || raise(ArgumentError, "Invalid #{label.delete_suffix(":")}: #{value.inspect} (expected a 6-digit RGB String, \"#RGB\", a named color Symbol, or an opaque Elements::Color)")
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Array[Hash[Symbol, untyped]]
    def self.drawing_color_transforms(value, path, context)
      drawing_list(value, path, context).map do |item|
        transform = drawing_hash(item, DRAWING_COLOR_TRANSFORM_KEYS, path, context, DRAWING_COLOR_TRANSFORM_ALIASES)
        type = drawing_enum(:color_transform, drawing_fetch(transform, :type, path, context), [*path, :type], context)
        if Ooxml::Writer::VALUELESS_COLOR_TRANSFORMS.include?(type)
          raise ArgumentError, "#{drawing_label([*path, :value], context)} is not taken with type: #{transform.fetch(:type).inspect}" if transform.key?(:value)

          { type: type }
        else
          spec = COLOR_TRANSFORM_NUMBERS.fetch(type, ANY_PERCENT)
          { type: type, val: drawing_number(drawing_fetch(transform, :value, path, context), spec, [*path, :value], context) }
        end
      end
    end

    # @api private
    #: (Symbol key, untyped value, Array[untyped] path, String context) -> untyped
    def self.drawing_line_value(key, value, path, context)
      case key
      when :color then drawing_color(value, [*path, key], context)
      when :width then drawing_number(value, LINE_WIDTH, [*path, key], context)
      when :miter_limit then drawing_number(value, MITER_LIMIT, [*path, key], context)
      when :custom_dash then drawing_custom_dash(value, [*path, [key]], context)
      when :head_end, :tail_end then drawing_line_end(value, [*path, key], context)
      else drawing_enum(DRAWING_LINE_ENUMS.fetch(key), value, [*path, key], context)
      end
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Array[Hash[Symbol, Integer]]
    def self.drawing_custom_dash(value, path, context)
      drawing_list(value, path, context).map do |item|
        stop = drawing_hash(item, DRAWING_DASH_STOP_NAMES.keys, path, context, DRAWING_DASH_STOP_ALIASES)
        DRAWING_DASH_STOP_NAMES.to_h do |key, held|
          [held, drawing_number(drawing_fetch(stop, key, path, context), POSITIVE_PERCENT, [*path, key], context)]
        end
      end
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, String?]
    def self.drawing_line_end(value, path, context)
      line_end = drawing_hash(value, DRAWING_LINE_END_NAMES.keys, path, context, DRAWING_LINE_END_ALIASES)
      line_end.to_h do |key, item|
        [DRAWING_LINE_END_NAMES.fetch(key), drawing_enum(DRAWING_LINE_END_ENUMS.fetch(key), item, [*path, key], context)]
      end
    end

    # @api private
    #: (Symbol key, untyped value, Array[untyped] path, String context) -> untyped
    def self.drawing_fill_value(key, value, path, context)
      case key
      when :color then drawing_color(value, path, context)
      when :gradient then drawing_gradient(value, path, context)
      when :pattern then drawing_pattern(value, path, context)
      else value
      end
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.drawing_gradient(value, path, context)
      label = drawing_label(path, context)
      gradient = drawing_hash(value, DRAWING_GRADIENT_KEYS, path, context, DRAWING_GRADIENT_ALIASES)
      raise ArgumentError, "#{label} takes angle: or path:, not both" if gradient.key?(:angle) && gradient.key?(:path)
      raise ArgumentError, "#{label} takes scaled: with angle: only" if gradient.key?(:scaled) && !gradient.key?(:angle)

      stops = drawing_gradient_stops(drawing_fetch(gradient, :stops, path, context), [*path, [:stops]], context)
      gradient.except(:stops).to_h { |key, item| drawing_gradient_value(key, item, path, context) }.merge(stops: stops)
    end

    # Returns the key the writer reads and the value it takes for a key of a gradient other
    # than its stops.
    #
    # @api private
    #: (Symbol key, untyped value, Array[untyped] path, String context) -> [Symbol, untyped]
    def self.drawing_gradient_value(key, value, path, context)
      case key
      when :angle then [key, drawing_number(value, TURN, [*path, key], context)]
      when :path, :flip then [key, drawing_enum(DRAWING_GRADIENT_ENUMS.fetch(key), value, [*path, key], context)]
      when :tile_rect then [key, drawing_rect(value, ANY_PERCENT, [*path, key], context).transform_keys(DRAWING_RECT_NAMES)]
      else [DRAWING_GRADIENT_FLAGS.fetch(key), drawing_flag(value, [*path, key], context)]
      end
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Array[Hash[Symbol, untyped]]
    def self.drawing_gradient_stops(value, path, context)
      stops = drawing_list(value, path, context)
      raise ArgumentError, "#{drawing_label(path, context)} takes 2 or more stops, not #{stops.size}" if stops.size < 2

      stops.map do |item|
        stop = drawing_hash(item, DRAWING_GRADIENT_STOP_KEYS, path, context, DRAWING_GRADIENT_STOP_ALIASES)
        {
          pos: drawing_number(drawing_fetch(stop, :position, path, context), FIXED_PERCENT, [*path, :position], context),
          color: drawing_color(drawing_fetch(stop, :color, path, context), [*path, :color], context)
        }
      end
    end

    # Returns the sides of a relative rectangle, given in percent, in thousandths of a percent.
    #
    # @api private
    #: (untyped value, Array[untyped] spec, Array[untyped] path, String context) -> Hash[Symbol, Integer]
    def self.drawing_rect(value, spec, path, context)
      rect = drawing_hash(value, DRAWING_RECT_NAMES.keys, path, context, DRAWING_RECT_ALIASES)
      rect.to_h { |side, item| [side, drawing_number(item, spec, [*path, side], context)] }
    end

    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.drawing_pattern(value, path, context)
      pattern = drawing_hash(value, DRAWING_PATTERN_KEYS, path, context, DRAWING_PATTERN_ALIASES)
      neutral = { preset: drawing_enum(:pattern_preset, drawing_fetch(pattern, :preset, path, context), [*path, :preset], context) }
      DRAWING_PATTERN_COLORS.each do |key, held|
        neutral[held] = drawing_color(pattern.fetch(key), [*path, key], context) if pattern.key?(key)
      end
      neutral
    end

    SHAPE_FONT_FORM = "{ bold:, italic:, size:, color:, name:, ... }"
    # The shape keywords the drawing writer reads as a Hash, with the keys it reads from each:
    # the effects, which it reads for every shape, the keywords of the text body, which it reads
    # for a shape that has text, and those of the paragraph it makes of text:.
    SHAPE_EFFECT_FORMS = {
      outer_shadow: "{ blur_rad:, dist:, dir:, algn:, rot_with_shape:, color:, alpha: }",
      inner_shadow: "{ blur_rad:, dist:, dir:, color:, alpha: }",
      glow: "{ rad:, color:, alpha: }",
      soft_edge: "{ rad: }",
      reflection: "{ blur_rad:, st_a:, end_a:, dist:, dir:, fade_dir:, sx:, sy:, kx:, ky:, algn:, rot_with_shape: }",
      blur: "{ rad:, grow: }"
    }.freeze
    SHAPE_FILL_FORMS = {
      gradient_fill: "{ stops: [{ pos:, color: }], angle:, scaled:, path:, flip:, rot_with_shape:, tile_rect: }",
      pattern_fill: "{ preset:, fg_color:, bg_color: }"
    }.freeze
    SHAPE_LINE_END_FORMS = { head_end: "{ type:, w:, len: }", tail_end: "{ type:, w:, len: }" }.freeze
    SHAPE_TEXT_BODY_FORMS = {
      text_insets: "{ left:, top:, right:, bottom: }",
      text_warp: "{ preset: }"
    }.freeze
    SHAPE_PARAGRAPH_FORMS = {
      text_font: SHAPE_FONT_FORM,
      text_end_para_rpr: SHAPE_FONT_FORM,
      text_def_rpr: SHAPE_FONT_FORM,
      text_indent: "{ left:, right:, indent: }",
      text_spacing: "{ line:, line_pct:, before:, before_pct:, after:, after_pct: }",
      text_bullet: "{ type:, char:, auto_type:, start_at:, color:, size_pts:, size_pct:, font: }"
    }.freeze
    private_constant :SHAPE_FILL_FORMS, :SHAPE_LINE_END_FORMS, :SHAPE_FONT_FORM, :SHAPE_EFFECT_FORMS, :SHAPE_TEXT_BODY_FORMS, :SHAPE_PARAGRAPH_FORMS

    # Raises for a shape keyword that the drawing writer reads as a Hash, or as an Array of
    # Hashes, and that holds a value of another kind, which the writer cannot read.
    #
    # A text keyword is checked only where the writer reads it: text_insets: and text_warp: for
    # a shape that has text: or text_paragraphs:, and the keywords of a paragraph for a shape
    # that has text: and no text_paragraphs:. Elsewhere the keyword is not written, whatever
    # it holds. nil and false stand for a keyword that is not given.
    #
    # @param shape [Hash] The keywords of the shape, text: included.
    # @return [Hash] The shape.
    # @raise [ArgumentError] If such a keyword holds a value the writer cannot read.
    # @api private
    #: (Hash[Symbol, untyped] shape) -> Hash[Symbol, untyped]
    def self.validate_shape_parts!(shape)
      forms = shape[:no_line] ? SHAPE_EFFECT_FORMS : SHAPE_EFFECT_FORMS.merge(SHAPE_LINE_END_FORMS)
      forms = forms.merge(SHAPE_FILL_FORMS) unless shape[:no_fill] || shape[:fill_color]
      validate_shape_list!(shape, :adjust_values, "{ name:, formula: }")
      validate_shape_list!(shape, :line_custom_dash, "{ d:, sp: }") unless shape[:no_line]
      forms = forms.merge(SHAPE_TEXT_BODY_FORMS) if shape[:text] || shape[:text_paragraphs]
      if shape[:text_paragraphs]
        validate_shape_list!(shape, :text_paragraphs, "{ text:, font:, align:, indent:, spacing:, bullet:, ... }")
      elsif shape[:text]
        forms = forms.merge(SHAPE_PARAGRAPH_FORMS)
        validate_shape_list!(shape, :text_tab_stops, "{ pos:, align: }")
      end
      forms.each do |key, form|
        value = shape[key]
        raise ArgumentError, "Invalid shape #{key}: #{value.inspect} (expected a Hash: #{form})" unless !value || value.is_a?(Hash)
      end
      shape
    end

    # Raises ArgumentError for a line option of a shape that holds a value the writer cannot
    # write, and warns for one that 0.4.0 rejects, as {validate_line_value!} and {warn_line_tokens}
    # describe. An option is checked only where the writer writes it: none of the outline with
    # no_line:, no line_dash: with line_custom_dash:, and the fonts as {validate_shape_parts!}
    # checks them, after which this is called.
    #
    # @param shape [Hash] The keywords of the shape, text: included.
    # @return [Hash] The shape.
    # @raise [ArgumentError] If a line option that is written holds such a value.
    # @api private
    #: (Hash[Symbol, untyped] shape) -> Hash[Symbol, untyped]
    def self.validate_shape_line_options!(shape)
      parts = [] #: Array[[untyped, Hash[Symbol, untyped]]]
      parts << [shape, shape[:line_custom_dash] ? SHAPE_CUSTOM_DASH_LINE_ENUMS : SHAPE_LINE_ENUMS] unless shape[:no_line]
      if (paragraphs = shape[:text_paragraphs])
        paragraphs.each { |paragraph| parts << [paragraph, paragraph[:runs] ? SHAPE_RUNS_LINE_ENUMS : SHAPE_PARAGRAPH_LINE_ENUMS] }
      elsif shape[:text]
        parts << [shape, SHAPE_TEXT_LINE_ENUMS]
      end
      parts.each do |value, enums|
        validate_nested_enums!(value, enums)
        warn_line_tokens(value, enums)
      end
      shape
    end

    # The writer goes through the value with each, so an empty collection of another kind
    # is written as an empty Array is.
    #
    # @api private
    #: (Hash[Symbol, untyped] shape, Symbol key, String form) -> void
    def self.validate_shape_list!(shape, key, form)
      value = shape[key]
      return if !value || (value.is_a?(Enumerable) && value.all?(Hash))

      raise ArgumentError, "Invalid shape #{key}: #{value.inspect} (expected an Array of Hashes: #{form})"
    end

    # The keywords of +shape+ that 0.4.0 rejects, each with what replaces it, as {rename_keywords}
    # takes them.
    SHAPE_KEYWORDS = {
      deprecated: {
        fill_color: "fill: { color: }", fill_alpha: "fill: { color: { alpha: } } in percent",
        fill_color_transforms: "fill: { color: { transforms: } }", no_fill: "fill: { none: true }",
        gradient_fill: "fill: { gradient: }", pattern_fill: "fill: { pattern: }",
        line_color: "line: { color: }", line_alpha: "line: { color: { alpha: } } in percent",
        line_color_transforms: "line: { color: { transforms: } }", line_width: "line: { width: } in points",
        no_line: "line: { none: true }", line_dash: "line: { dash: }", line_custom_dash: "line: { custom_dash: }",
        line_cap: "line: { cap: }", line_align: "line: { alignment: }", line_compound: "line: { compound: }",
        line_join: "line: { join: }", line_miter_limit: "line: { miter_limit: } in percent",
        head_end: "line: { head_end: }", tail_end: "line: { tail_end: }",
        outer_shadow: "effects: { outer_shadow: }", inner_shadow: "effects: { inner_shadow: }", glow: "effects: { glow: }",
        soft_edge: "effects: { soft_edge: }", reflection: "effects: { reflection: }", blur: "effects: { blur: }",
        text_font: "font:", text_end_para_rpr: "end_paragraph_font:",
        text_align: "paragraph: { alignment: }", text_font_align: "paragraph: { font_alignment: }",
        text_def_tab_sz: "paragraph: { default_tab_size: } in points", text_indent: "paragraph: { margin_left:, margin_right:, indent: } in points",
        text_spacing: "paragraph: { spacing: }", text_rtl: "paragraph: { rtl: }", text_ea_ln_brk: "paragraph: { east_asian_line_break: }",
        text_latin_ln_brk: "paragraph: { latin_line_break: }", text_hanging_punct: "paragraph: { hanging_punctuation: }",
        text_tab_stops: "paragraph: { tab_stops: }", text_bullet: "paragraph: { bullet: }", text_level: "paragraph: { level: }",
        text_def_rpr: "paragraph: { default_font: }",
        text_rot: "text_body: { rotation: } in degrees", text_wrap: "text_body: { wrap: }", text_anchor: "text_body: { anchor: }",
        text_anchor_ctr: "text_body: { anchor_center: }", text_vert_overflow: "text_body: { vertical_overflow: }",
        text_horz_overflow: "text_body: { horizontal_overflow: }", text_spc_first_last_para: "text_body: { spacing_first_last_paragraph: }",
        text_num_col: "text_body: { column_count: }", text_spc_col: "text_body: { column_spacing: } in points",
        text_rtl_col: "text_body: { rtl_columns: }", text_from_word_art: "text_body: { from_word_art: }", text_upright: "text_body: { upright: }",
        text_compat_ln_spc: "text_body: { compatible_line_spacing: }", text_force_aa: "text_body: { force_anti_alias: }",
        text_vertical: "text_body: { vertical: }", text_insets: "text_body: { insets: } in points", text_warp: "text_body: { warp: }",
        autofit: "text_body: { autofit: }", text_paragraphs: "paragraphs:",
        textlink: "text_link:", f_locks_text: "locks_text:", no_grp: "no_group:", no_rot: "no_rotation:"
      }.freeze,
      nested: { adjust_values: { deprecated: { fmla: "formula:" }.freeze }.freeze }.freeze
    }.freeze
    # The nested keywords of a shape, each with the keywords a shape holds what it gives under.
    SHAPE_NESTED_KEYWORDS = {
      line: %i[
        line_color line_alpha line_color_transforms line_width no_line line_dash line_custom_dash line_cap line_align
        line_compound line_join line_miter_limit head_end tail_end
      ].freeze,
      fill: %i[fill_color fill_alpha fill_color_transforms no_fill gradient_fill pattern_fill].freeze,
      effects: %i[outer_shadow inner_shadow glow soft_edge reflection blur].freeze,
      font: %i[text_font].freeze, end_paragraph_font: %i[text_end_para_rpr].freeze,
      paragraph: %i[
        text_align text_font_align text_def_tab_sz text_indent text_spacing text_rtl text_ea_ln_brk text_latin_ln_brk text_hanging_punct
        text_tab_stops text_bullet text_level text_def_rpr
      ].freeze,
      text_body: %i[
        text_rot text_wrap text_anchor text_anchor_ctr text_vert_overflow text_horz_overflow text_spc_first_last_para text_num_col text_spc_col
        text_rtl_col text_from_word_art text_upright text_compat_ln_spc text_force_aa text_vertical text_insets text_warp autofit
      ].freeze,
      paragraphs: %i[text_paragraphs].freeze,
      text_link: %i[textlink].freeze, locks_text: %i[f_locks_text].freeze, no_group: %i[no_grp].freeze, no_rotation: %i[no_rot].freeze
    }.freeze
    # The keywords of the one paragraph of a shape, which are not given beside +paragraphs:+.
    SHAPE_PARAGRAPH_KEYWORDS = %i[text paragraph font end_paragraph_font].freeze
    # The nested keywords of the text of a shape. A shape that is given one holds a text, for
    # the writer writes the text body of a shape that holds a text only.
    SHAPE_TEXT_KEYWORDS = %i[font end_paragraph_font paragraph text_body].freeze
    # The keys a shape holds the color of its fill and of its line under: the color, its
    # opacity, and its transforms.
    SHAPE_FILL_COLOR = %i[fill_color fill_alpha fill_color_transforms].freeze
    SHAPE_LINE_COLOR = %i[line_color line_alpha line_color_transforms].freeze
    # The key a shape holds each key of what {drawing_line} returns under, the color aside.
    SHAPE_LINE_NAMES = {
      width: :line_width, dash: :line_dash, custom_dash: :line_custom_dash, cap: :line_cap, compound: :line_compound,
      alignment: :line_align, join: :line_join, miter_limit: :line_miter_limit, head_end: :head_end, tail_end: :tail_end
    }.freeze
    # The numbers of the nested keywords of a shape that {drawing_number} takes: a length in
    # points, and the skew of a reflection, which the schema takes between a quarter turn each way.
    SHAPE_LENGTH = LINE_WIDTH
    SHAPE_SKEW = [(-89.9999..89.9999), :degrees].freeze
    # The keys of each nested part of a shape: the key a shape holds the value under (an Array
    # for a key of a Hash the shape holds, nil for a part whose keys the holder holds itself),
    # the kind of the value as {shape_value} takes it, what that kind needs, and true for a key
    # that has to be given.
    SHAPE_OUTER_SHADOW = Ractor.make_shareable({
                                                 blur_radius: [:blur_rad, :number, SHAPE_LENGTH], distance: [:dist, :number, SHAPE_LENGTH], direction: [:dir, :number, TURN],
                                                 alignment: %i[algn enum rect_alignment], rotate_with_shape: %i[rot_with_shape bool], color: [nil, :shape_effect_color, nil, true]
                                               })
    SHAPE_INNER_SHADOW = Ractor.make_shareable(SHAPE_OUTER_SHADOW.slice(:blur_radius, :distance, :direction, :color))
    SHAPE_GLOW = Ractor.make_shareable({ radius: [:rad, :number, SHAPE_LENGTH], color: [nil, :shape_effect_color, nil, true] })
    SHAPE_SOFT_EDGE = Ractor.make_shareable({ radius: [:rad, :number, SHAPE_LENGTH, true] })
    SHAPE_REFLECTION = Ractor.make_shareable({
                                               blur_radius: [:blur_rad, :number, SHAPE_LENGTH], start_alpha: [:st_a, :number, FIXED_PERCENT], end_alpha: [:end_a, :number, FIXED_PERCENT],
                                               distance: [:dist, :number, SHAPE_LENGTH], direction: [:dir, :number, TURN], fade_direction: [:fade_dir, :number, TURN],
                                               scale_x: [:sx, :number, ANY_PERCENT], scale_y: [:sy, :number, ANY_PERCENT], skew_x: [:kx, :number, SHAPE_SKEW], skew_y: [:ky, :number, SHAPE_SKEW],
                                               alignment: %i[algn enum rect_alignment], rotate_with_shape: %i[rot_with_shape bool]
                                             })
    SHAPE_BLUR = Ractor.make_shareable({ radius: [:rad, :number, SHAPE_LENGTH], grow: %i[grow bool] })
    SHAPE_EFFECTS = Ractor.make_shareable({
                                            outer_shadow: [:outer_shadow, :part, SHAPE_OUTER_SHADOW], inner_shadow: [:inner_shadow, :part, SHAPE_INNER_SHADOW],
                                            glow: [:glow, :part, SHAPE_GLOW], soft_edge: [:soft_edge, :part, SHAPE_SOFT_EDGE],
                                            reflection: [:reflection, :part, SHAPE_REFLECTION], blur: [:blur, :part, SHAPE_BLUR]
                                          })
    # The keys of +font:+ of a shape, of a paragraph, and of a run. The size, the spacing, and
    # the kerning are in points, which the shape holds in hundredths of a point.
    SHAPE_FONT = Ractor.make_shareable({
                                         bold: %i[bold flag], italic: %i[italic flag], size: [:size, :text_points, (1..409)],
                                         underline: %i[underline enum text_underline], strike: %i[strike enum text_strike], baseline: [:baseline, :number, ANY_PERCENT],
                                         spacing: [:spacing, :text_points, (-4000..4000)], kerning: [:kern, :text_points, (0..4000)], capitals: %i[cap enum text_capitals],
                                         language: %i[lang string], alternative_language: %i[alt_lang string], no_proof: %i[no_proof flag],
                                         normalize_height: %i[normalize_h flag], kumimoji: %i[kumimoji flag], dirty: %i[dirty flag], smart_tag_clean: %i[smt_clean flag],
                                         error: %i[err flag], bookmark: %i[bmk string], color: %i[color shape_held_color], highlight: %i[highlight shape_held_color],
                                         name: %i[name string], east_asian_font: %i[ea_font string], complex_script_font: %i[cs_font string], symbol_font: %i[sym_font string],
                                         underline_line_follows_text: %i[u_ln_tx mark], underline_fill_follows_text: %i[u_fill_tx mark],
                                         line: [nil, :shape_font_line], effects: [nil, :part, SHAPE_EFFECTS]
                                       })
    # The keys of the line of a font that a shape can hold, under the keys it holds them.
    SHAPE_FONT_LINE_NAMES = { width: :line_width, dash: :line_dash, cap: :line_cap, join: :line_join, miter_limit: :line_miter_limit }.freeze
    # The numbers of +paragraph:+ that {drawing_number} takes: a position, which the schema takes
    # as a 32-bit number of English Metric Units, a margin, an indent, and a spacing in percent.
    SHAPE_COORDINATE = [(-169_093..169_093), :points].freeze
    SHAPE_TEXT_MARGIN = [(0..4032), :points].freeze
    SHAPE_TEXT_INDENT = [(-4032..4032), :points].freeze
    SHAPE_SPACING_PERCENT = [(0..13_200), :percent].freeze
    # The keys of +spacing:+, +tab_stops:+, and +bullet:+ of a paragraph, and of +paragraph:+.
    SHAPE_SPACING = Ractor.make_shareable({
                                            line: [:line, :text_points, (0..1584)], line_percent: [:line_pct, :number, SHAPE_SPACING_PERCENT],
                                            before: [:before, :text_points, (0..1584)], before_percent: [:before_pct, :number, SHAPE_SPACING_PERCENT],
                                            after: [:after, :text_points, (0..1584)], after_percent: [:after_pct, :number, SHAPE_SPACING_PERCENT]
                                          })
    SHAPE_TAB_STOP = Ractor.make_shareable({ position: [:pos, :number, SHAPE_COORDINATE, true], alignment: %i[align enum text_tab_alignment] })
    SHAPE_BULLET = Ractor.make_shareable({
                                           type: [:type, :enum, :text_bullet_type, true], character: %i[char string], auto_type: %i[auto_type enum text_autonumber_scheme],
                                           start_at: [:start_at, :integer, (1..32_767)], color: %i[color shape_held_color], size: [:size_pts, :text_points, (1..4000)],
                                           size_percent: [:size_pct, :number, [(25..400), :percent]], font_name: %i[font string]
                                         })
    # The key a bullet of each type has to have and no other type may have, and the words for it.
    SHAPE_BULLET_NEEDS = { "char" => :char, "auto" => :auto_type }.freeze
    SHAPE_BULLET_PAIRS = { char: "character: with type: :character", auto_type: "auto_type: with type: :auto_number" }.freeze
    SHAPE_PARAGRAPH = Ractor.make_shareable({
                                              alignment: %i[align enum text_alignment], font_alignment: %i[font_align enum text_font_alignment],
                                              default_tab_size: [:def_tab_sz, :number, SHAPE_COORDINATE], margin_left: [%i[indent left], :number, SHAPE_TEXT_MARGIN],
                                              margin_right: [%i[indent right], :number, SHAPE_TEXT_MARGIN], indent: [%i[indent indent], :number, SHAPE_TEXT_INDENT],
                                              spacing: %i[spacing shape_spacing], rtl: %i[rtl flag], east_asian_line_break: %i[ea_ln_brk flag], latin_line_break: %i[latin_ln_brk flag],
                                              hanging_punctuation: %i[hanging_punct flag], tab_stops: [:tab_stops, :list, SHAPE_TAB_STOP], bullet: %i[bullet shape_bullet],
                                              level: [:level, :integer, (0..8)], default_font: [:def_rpr, :part, SHAPE_FONT]
                                            })
    # The keys of +insets:+, +warp:+, and +autofit:+ of a text body, and of +text_body:+, which a
    # shape holds as keywords of its own.
    SHAPE_INSETS = Ractor.make_shareable({
                                           left: [:left, :number, SHAPE_COORDINATE], top: [:top, :number, SHAPE_COORDINATE],
                                           right: [:right, :number, SHAPE_COORDINATE], bottom: [:bottom, :number, SHAPE_COORDINATE]
                                         })
    SHAPE_WARP = Ractor.make_shareable({ preset: [:preset, :enum, :text_warp_preset, true] })
    SHAPE_AUTOFIT = Ractor.make_shareable({
                                            type: [:type, :enum, :text_autofit_type, true], font_scale: [:font_scale, :number, [(1..100), :percent]],
                                            line_spacing_reduction: [:ln_spc_reduction, :number, SHAPE_SPACING_PERCENT]
                                          })
    SHAPE_TEXT_BODY = Ractor.make_shareable({
                                              rotation: [:text_rot, :number, ANY_DEGREES], wrap: %i[text_wrap enum text_wrap], anchor: %i[text_anchor enum text_anchor],
                                              anchor_center: %i[text_anchor_ctr flag], vertical_overflow: %i[text_vert_overflow enum text_vertical_overflow],
                                              horizontal_overflow: %i[text_horz_overflow enum text_horizontal_overflow], spacing_first_last_paragraph: %i[text_spc_first_last_para flag],
                                              column_count: [:text_num_col, :integer, (1..16)], column_spacing: [:text_spc_col, :number, [(0..169_093), :points]],
                                              rtl_columns: %i[text_rtl_col flag], from_word_art: %i[text_from_word_art flag], upright: %i[text_upright flag],
                                              compatible_line_spacing: %i[text_compat_ln_spc flag], force_anti_alias: %i[text_force_aa flag], vertical: %i[text_vertical enum text_direction],
                                              insets: [:text_insets, :part, SHAPE_INSETS], warp: [:text_warp, :part, SHAPE_WARP], autofit: %i[autofit shape_autofit]
                                            })
    # The keys of a run and of an entry of +paragraphs:+. An entry holds the keys of its
    # +paragraph:+ as keys of its own.
    SHAPE_RUN = Ractor.make_shareable({ text: [:text, :string, nil, true], font: [:font, :part, SHAPE_FONT] })
    SHAPE_PARAGRAPHS = Ractor.make_shareable({
                                               text: %i[text string], runs: [:runs, :list, SHAPE_RUN], font: [:font, :part, SHAPE_FONT], paragraph: [nil, :part, SHAPE_PARAGRAPH],
                                               end_paragraph_font: [:end_para_rpr, :part, SHAPE_FONT]
                                             })
    # The nested keywords of a shape that {shape_part} converts, as keys of a part.
    SHAPE_PARTS = Ractor.make_shareable({
                                          effects: [nil, :part, SHAPE_EFFECTS], font: [:text_font, :part, SHAPE_FONT], end_paragraph_font: [:text_end_para_rpr, :part, SHAPE_FONT],
                                          text_body: [nil, :part, SHAPE_TEXT_BODY], paragraphs: %i[text_paragraphs shape_paragraphs],
                                          text_link: %i[textlink string], locks_text: %i[f_locks_text flag], no_group: %i[no_grp flag], no_rotation: %i[no_rot flag]
                                        })
    # The parts of +effects:+, which a shape can hold without a key: the writer writes such an effect.
    SHAPE_EFFECT_PARTS = Ractor.make_shareable(SHAPE_EFFECTS.values.map { |field| field.fetch(2) })
    # The keys of a bullet that the writer writes for each type, and the types of autofit.
    SHAPE_BULLET_KEYS = { "none" => %i[type].freeze, "char" => %i[type char].freeze, "auto" => %i[type auto_type start_at].freeze }.freeze
    SHAPE_AUTOFIT_KEYS = { "none" => %i[type].freeze, "shape" => %i[type].freeze, "normal" => %i[type font_scale ln_spc_reduction].freeze }.freeze
    # The keys of an entry of +adjust_values:+ that gives its formula as +formula:+.
    SHAPE_ADJUST_VALUE = Ractor.make_shareable({ name: [:name, :string, nil, true], formula: [:fmla, :string, nil, true] })
    private_constant :SHAPE_KEYWORDS, :SHAPE_NESTED_KEYWORDS, :SHAPE_FILL_COLOR, :SHAPE_LINE_COLOR, :SHAPE_LINE_NAMES,
                     :SHAPE_TEXT_KEYWORDS, :SHAPE_FONT, :SHAPE_FONT_LINE_NAMES, :SHAPE_COORDINATE, :SHAPE_TEXT_MARGIN, :SHAPE_TEXT_INDENT,
                     :SHAPE_SPACING_PERCENT, :SHAPE_SPACING, :SHAPE_TAB_STOP, :SHAPE_BULLET, :SHAPE_BULLET_NEEDS, :SHAPE_BULLET_PAIRS, :SHAPE_PARAGRAPH,
                     :SHAPE_INSETS, :SHAPE_WARP, :SHAPE_AUTOFIT, :SHAPE_TEXT_BODY, :SHAPE_PARAGRAPH_KEYWORDS, :SHAPE_RUN, :SHAPE_PARAGRAPHS,
                     :SHAPE_ADJUST_VALUE, :SHAPE_EFFECT_PARTS, :SHAPE_BULLET_KEYS, :SHAPE_AUTOFIT_KEYS,
                     :SHAPE_LENGTH, :SHAPE_SKEW, :SHAPE_OUTER_SHADOW, :SHAPE_INNER_SHADOW, :SHAPE_GLOW,
                     :SHAPE_SOFT_EDGE, :SHAPE_REFLECTION, :SHAPE_BLUR, :SHAPE_EFFECTS, :SHAPE_PARTS

    # Returns the keywords of +shape+ with the names checked, and warns for each keyword that
    # 0.4.0 rejects. The colors of the keywords a shape holds are normalized; the nested
    # keywords are returned as they were given, for {held_shape_keywords} to convert.
    #
    # @param opts [Hash] The keywords of +shape+ other than the ones of its signature.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or +edit_as:+ or a color is not what its keyword takes.
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.shape_keywords(opts)
      opts = validate_allowed_keywords(opts, allowed: SHAPE_KEYS, context: "shape", changes: SHAPE_KEYWORDS)
      normalize_shape_colors!(validate_enum_fields!(opts, { edit_as: :edit_as }))
    end

    # Returns +opts+ with the nested keywords of a shape stored as a shape holds them today, in
    # the units and tokens of DrawingML: +line:+ and +fill:+ as {shape_line} and {shape_fill}
    # return them, and +effects:+ as {shape_part} returns it. A nested keyword that is nil is one that is not given; it takes the keywords
    # it replaces that are nil with it. The other keys are returned as they are.
    #
    # @param opts [Hash{Symbol => Object}] Keywords of a shape.
    # @param context [String] What takes the keywords, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a nested keyword is given together with a keyword it replaces,
    #   or a value is not what its keyword takes.
    # @api private
    #: (Hash[Symbol, untyped] opts, String context) -> Hash[Symbol, untyped]
    def self.held_shape_keywords(opts, context)
      check_shape_paragraphs(opts, context)
      held = SHAPE_NESTED_KEYWORDS.reduce(opts.except(*SHAPE_NESTED_KEYWORDS.keys)) do |held, (key, replaced)|
        next held unless opts.key?(key)

        kept = held.reject { |name, item| item.nil? && replaced.include?(name) }
        value = opts.fetch(key)
        next kept if value.nil?

        both = replaced.find { |name| kept.key?(name) }
        raise ArgumentError, "#{context} takes #{key.inspect} or #{both.inspect}, not both" if both

        kept.update(shape_keyword(key, value, context))
      end
      shape_adjust_values(held, context)
    end

    # Returns +held+ with the entries of +adjust_values:+ as a shape holds them, when an entry
    # gives its formula as +formula:+: each entry is then a Hash of +name:+ and +formula:+,
    # both Strings, and is held as <tt>{ name:, fmla: }</tt>. Adjust values that give no
    # +formula:+ are the ones of the 0.3 series and are returned as they are.
    #
    # @raise [ArgumentError] If an entry of such adjust values is not a Hash of the two Strings.
    # @api private
    #: (Hash[Symbol, untyped] held, String context) -> Hash[Symbol, untyped]
    def self.shape_adjust_values(held, context)
      values = held[:adjust_values]
      return held unless values.is_a?(Array) && values.any? { |entry| entry.is_a?(Hash) && entry.key?(:formula) }

      held.merge(adjust_values: shape_value(:list, SHAPE_ADJUST_VALUE, values, [:adjust_values], context))
    end

    # Raises if +opts+ gives a text of several paragraphs, as +paragraphs:+ or as the
    # +text_paragraphs+ a shape holds, and a nested keyword of the one paragraph of a shape,
    # which a shape with several paragraphs does not write. A loaded shape holds its text
    # beside +text_paragraphs+, so +text:+ raises beside +paragraphs:+ only.
    #
    # @raise [ArgumentError] If +paragraph:+, +font:+, or +end_paragraph_font:+ is given beside the paragraphs, or
    #   +text:+ beside +paragraphs:+.
    # @api private
    #: (Hash[Symbol, untyped] opts, String context) -> void
    def self.check_shape_paragraphs(opts, context)
      given = %i[paragraphs text_paragraphs].find { |key| !opts[key].nil? }
      return unless given

      both = SHAPE_PARAGRAPH_KEYWORDS.find { |key| !opts[key].nil? && !(key.equal?(:text) && given.equal?(:text_paragraphs)) }
      raise ArgumentError, "#{context} takes #{given.inspect} or #{both.inspect}, not both" if both
    end

    # Returns the keywords of a shape that a builder takes as the builder holds them: the
    # nested keywords converted as {held_shape_keywords} describes, and the text that
    # {shape_text} gives.
    #
    # @param opts [Hash{Symbol => Object}] The keywords of the shape, with +text:+ among them.
    # @param context [String] What takes the keywords, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] As {held_shape_keywords} raises.
    # @api private
    #: (Hash[Symbol, untyped] opts, String context) -> Hash[Symbol, untyped]
    def self.held_shape(opts, context)
      held = check_option_types(:shape, held_shape_keywords(opts, context))
      held.merge(text: shape_text(opts, held, held.fetch(:text))&.to_s)
    end

    # Returns the text a shape holds: +text+, or an empty text when +opts+ gives a nested
    # keyword of the text of a shape and the shape has no text. The writer writes the text
    # body, and with it the font, the paragraph, and the body properties, for a shape that
    # holds a text only.
    #
    # @param opts [Hash{Symbol => Object}] The keywords as they were given.
    # @param held [Hash{Symbol => Object}] The keywords as the shape holds them.
    # @param text [String, nil] The text of the shape.
    # @return [String, nil]
    # @api private
    #: (Hash[Symbol, untyped] opts, Hash[Symbol, untyped] held, untyped text) -> untyped
    def self.shape_text(opts, held, text)
      return text if text || held[:text] || held[:text_paragraphs] || SHAPE_TEXT_KEYWORDS.none? { |key| opts[key] }

      ""
    end

    # Returns the keywords a shape holds that the nested keywords among +keys+ replace.
    #
    # @api private
    #: (Array[Symbol] keys) -> Array[Symbol]
    def self.replaced_shape_keywords(keys)
      SHAPE_NESTED_KEYWORDS.slice(*keys).values.flatten
    end

    # Returns what the +changes+ of a shape that holds +held+ change of its text besides themselves. A
    # text and paragraphs are two forms of what the shape says, and one replaces the other. A shape of
    # one paragraph that was read holds both when parts of it have a font of their own: a font for
    # the whole text replaces those, and the other keywords of the paragraph leave them.
    #
    # @api private
    #: (Hash[Symbol, untyped] changes, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.changed_shape_text(changes, held)
      return { text: nil } if changes.key?(:paragraphs) && held.key?(:text)

      paragraphs = held[:text_paragraphs]
      return {} if paragraphs.nil? || changes.key?(:paragraphs) || changes.key?(:text_paragraphs)
      return { text_paragraphs: nil } if changes.key?(:text)
      return {} if paragraphs.size != 1 || held[:text].nil?
      return { text_paragraphs: nil } if changes.key?(:font) || changes.key?(:text_font)

      nested = changes.slice(:paragraph, :end_paragraph_font)
      names = replaced_shape_keywords(nested.keys)
      given = { **names.to_h { |name| [name, nil] }, **held_shape_keywords(nested, "Elements::Shape"),
                **changes.slice(*replaced_shape_keywords(%i[paragraph end_paragraph_font])) }
      return {} if given.empty?

      { **given, text_paragraphs: [paragraphs.fetch(0).merge(given.transform_keys { |name| name.name.delete_prefix("text_").to_sym }).compact] }
    end

    # Returns the keys a shape holds for the nested keyword +key+ and its +value+.
    #
    # @api private
    #: (Symbol key, untyped value, String context) -> Hash[Symbol, untyped]
    def self.shape_keyword(key, value, context)
      case key
      when :line then shape_line(value, context)
      when :fill then shape_fill(value, context)
      when :text_link then { textlink: shape_string(value, [key], context).delete_prefix("=") }
      when :paragraph then shape_part(value, SHAPE_PARAGRAPH, [key], context).transform_keys { |name| :"text_#{name}" }
      else shape_field(SHAPE_PARTS.fetch(key), value, [key], context)
      end
    end

    # Checks a nested part of a shape, such as +effects:+ or one effect in it, and returns it
    # as a shape holds it: the value of each key converted as {shape_value} describes and stored
    # under the key the writer reads. A key that is nil is a key that is not given.
    #
    # @param value [Hash] The part.
    # @param fields [Hash{Symbol => Array}] The keys of the part: for each, the key a shape holds
    #   the value under (an Array for a key inside a Hash, nil for a value that is a Hash of
    #   several keys of the holder), the kind of the value, what the kind needs, and true for a
    #   key that has to be given.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the part, as in {drawing_line}.
    # @param context [String] What takes the keyword, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +value+ is not a Hash, has an unknown key, lacks a key that has
    #   to be given, or holds a value that its key does not take.
    # @api private
    #: (untyped value, Hash[Symbol, Array[untyped]] fields, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.shape_part(value, fields, path, context)
      aliases = fields.to_h { |key, field| [Array(field.first).last, key] }
      part = drawing_hash(value, fields.keys, path, context, aliases)
      fields.each { |key, (_name, _kind, _argument, required)| drawing_fetch(part, key, path, context) if required }
      held = part.reduce({}) do |held, (key, item)|
        held.merge(shape_field(fields.fetch(key), item, [*path, key], context)) { |_name, first, second| first.merge(second) }
      end
      held.compact
    end

    # Returns the value of a key of a nested part under the key a shape holds it.
    #
    # @api private
    #: (Array[untyped] field, untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.shape_field(field, value, path, context)
      name, kind, argument = field
      Array(name).reverse.reduce(shape_value(kind, argument, value, path, context)) { |inner, key| { key => inner } }
    end

    # Returns a value of a nested part of a shape as a shape holds it. +kind+ is +:flag+ (true,
    # or false, which is held as 0 so that the writer writes it), +:bool+ (true or false),
    # +:mark+ (true, or false, which is held as nil: a key that is not given), +:enum+ (a
    # canonical Symbol of the category +argument+, held as its OOXML token), +:number+ (a number
    # as {drawing_number} takes it for +argument+), +:text_points+ (a number of points in the
    # Range +argument+, held in hundredths of a point), +:integer+ (an Integer in the Range
    # +argument+), +:string+ (a String), +:part+ (a Hash of the keys +argument+), +:list+ (an
    # Array of such Hashes), or the name of the method that converts the value.
    #
    # @api private
    #: (Symbol kind, untyped argument, untyped value, Array[untyped] path, String context) -> untyped
    def self.shape_value(kind, argument, value, path, context)
      case kind
      when :flag then drawing_flag(value, path, context) || 0
      when :bool then drawing_flag(value, path, context)
      when :mark then drawing_flag(value, path, context) || nil
      when :text_points then shape_text_points(value, argument, path, context)
      when :string then shape_string(value, path, context)
      when :integer then shape_integer(value, argument, path, context)
      when :list then drawing_list(value, path, context).map { |item| shape_part(item, argument, [*path[...-1], [path.last]], context) }
      when :enum then drawing_enum(argument, value, path, context)
      when :number then drawing_number(value, argument, path, context)
      when :part then shape_part(value, argument, path, context)
      else public_send(kind, value, path, context)
      end
    end

    # Returns +value+, a number of points in +range+, in hundredths of a point, which is how
    # DrawingML stores the size and the spacing of text.
    #
    # @raise [ArgumentError] If +value+ is not an Integer or a Float inside +range+.
    # @api private
    #: (untyped value, Range[Integer] range, Array[untyped] path, String context) -> Integer
    def self.shape_text_points(value, range, path, context)
      drawing_number(value, [range, :points], path, context)
      (value * 100).round
    end

    # Returns +value+, which is an Integer in +range+.
    #
    # @raise [ArgumentError] If +value+ is anything else.
    # @api private
    #: (untyped value, Range[Integer] range, Array[untyped] path, String context) -> Integer
    def self.shape_integer(value, range, path, context)
      return value if value.instance_of?(Integer) && range.cover?(value)

      raise ArgumentError, "Invalid #{drawing_subject(path, context)}: #{value.inspect} (expected an Integer from #{range.begin} to #{range.end})"
    end

    # Returns +spacing:+ of a paragraph as the paragraph of a shape holds it. The line spacing,
    # the space before, and the space after are each given in points or in percent.
    #
    # @raise [ArgumentError] If one of the three is given in both units.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, Integer]
    def self.shape_spacing(value, path, context)
      spacing = shape_part(value, SHAPE_SPACING, path, context)
      both = %i[line before after].find { |key| spacing.key?(key) && spacing.key?(:"#{key}_pct") }
      raise ArgumentError, "#{drawing_label(path, context)} takes #{both}: or #{both}_percent:, not both" if both

      spacing
    end

    # Returns +bullet:+ of a paragraph as the paragraph of a shape holds it.
    #
    # @raise [ArgumentError] If +character:+ is given without <tt>type: :character</tt> or the
    #   type without it, +auto_type:+ without <tt>type: :auto_number</tt> or the type without
    #   it, +start_at:+ with another type, or +size:+ with +size_percent:+.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.shape_bullet(value, path, context)
      bullet = shape_part(value, SHAPE_BULLET, path, context)
      label = drawing_label(path, context)
      needed = SHAPE_BULLET_NEEDS[bullet.fetch(:type)]
      SHAPE_BULLET_PAIRS.each do |key, pair|
        raise ArgumentError, "#{label} takes #{pair}, and only with it" unless bullet.key?(key) == needed.equal?(key)
      end
      raise ArgumentError, "#{label} takes start_at: with type: :auto_number only" if bullet.key?(:start_at) && !bullet.key?(:auto_type)
      raise ArgumentError, "#{label} takes size: or size_percent:, not both" if bullet.key?(:size_pts) && bullet.key?(:size_pct)

      bullet
    end

    # Returns +autofit:+ of a text body as a shape holds it: the token of the type for a Symbol
    # (+:none+, +:normal+, +:shape+) and for a Hash of +type:+ alone, and a Hash with the token
    # under +type+ for a Hash with +font_scale:+ or +line_spacing_reduction:+ in percent.
    #
    # @raise [ArgumentError] If a scale or a reduction is given with a type other than +:normal+.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> (String | Hash[Symbol, untyped])?
    def self.shape_autofit(value, path, context)
      value = drawing_value(value)
      return drawing_enum(:text_autofit_type, value, path, context) unless value.is_a?(Hash)

      autofit = shape_part(value, SHAPE_AUTOFIT, path, context)
      type = autofit.fetch(:type)
      return type if autofit.one?
      return autofit if type == "normal"

      raise ArgumentError, "#{drawing_label(path, context)} takes font_scale: and line_spacing_reduction: with type: :normal only"
    end

    # Returns +paragraphs:+ of a shape as a shape holds it: one Hash for each paragraph, with
    # its text or its runs, its fonts, and the keys of its +paragraph:+.
    #
    # @raise [ArgumentError] If there is no paragraph, or a paragraph gives +runs:+ with +text:+ or +font:+.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Array[Hash[Symbol, untyped]]
    def self.shape_paragraphs(value, path, context)
      label = drawing_label(path, context)
      entries = shape_value(:list, SHAPE_PARAGRAPHS, own_value(value), path, context)
      raise ArgumentError, "#{label} takes one paragraph or more" if entries.empty?
      raise ArgumentError, "#{label} takes runs:, or text: and font:, in a paragraph, not both" if entries.any? { |entry| entry.key?(:runs) && (entry.key?(:text) || entry.key?(:font)) }

      entries
    end

    # Returns +value+, which is a String.
    #
    # @raise [ArgumentError] If +value+ is anything else.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> String
    def self.shape_string(value, path, context)
      return value if value.is_a?(String)

      raise ArgumentError, "Invalid #{drawing_subject(path, context)}: #{value.inspect} (expected a String)"
    end

    # Returns a color of the text of a shape as a shape holds it: <tt>"RRGGBB"</tt>, or
    # <tt>{ scheme: }</tt> with the alpha and the transforms of the color inside it.
    #
    # @raise [ArgumentError] If an RGB color has an alpha or transforms, which the text of a
    #   shape cannot hold yet.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> (String | Hash[Symbol, untyped])
    def self.shape_held_color(value, path, context)
      held_drawing_color(drawing_color(value, path, context), path, context)
    end

    # Returns +line:+ of a font as the font of a shape holds it, under +line_color+,
    # +line_width+, +line_dash+, +line_cap+, +line_join+, and +line_miter_limit+.
    #
    # @raise [ArgumentError] If the line has another key, which the font of a shape cannot hold yet.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.shape_font_line(value, path, context)
      line = drawing_line(value, path, context).except(:width_points)
      unavailable = line.keys.find { |key| !key.equal?(:color) && !SHAPE_FONT_LINE_NAMES.key?(key) }
      raise ArgumentError, "#{drawing_label([*path, unavailable], context)} is not available for the font of a shape yet; its line takes color:, width:, dash:, cap:, join:, and miter_limit:" if unavailable

      held = line.slice(*SHAPE_FONT_LINE_NAMES.keys).transform_keys(SHAPE_FONT_LINE_NAMES)
      line.key?(:color) ? held.merge(line_color: held_drawing_color(line.fetch(:color), [*path, :color], context)) : held
    end

    # Returns the color of an effect as the effect holds it: +color:+ as <tt>"RRGGBB"</tt> or
    # <tt>{ scheme: }</tt>, with the transforms of a scheme color inside it, and +alpha:+ in
    # thousandths of a percent.
    #
    # @raise [ArgumentError] If an RGB color has transforms, which an effect cannot hold yet.
    # @api private
    #: (untyped value, Array[untyped] path, String context) -> Hash[Symbol, untyped]
    def self.shape_effect_color(value, path, context)
      color = drawing_color(value, path, context)
      raise ArgumentError, "#{drawing_label(path, context)} takes transforms: with scheme: only; with rgb: they are not available for #{context} yet" if color.key?(:rgb) && color.key?(:transforms)

      { color: color.fetch(:rgb) { color.slice(:scheme, :transforms) }, alpha: color[:alpha] }.compact
    end

    # Returns what a shape holds for the nested keyword +key+, one of +:effects+, +:text_body+,
    # +:text_link+, +:locks_text+, +:no_group+, and +:no_rotation+, in the form of that
    # keyword: the units, the names, and the Symbols it takes, and only what the writer writes.
    #
    # @param key [Symbol] The nested keyword.
    # @param held [Hash{Symbol => Object}, nil] The keywords a shape holds.
    # @return [Object, nil] nil for a part the shape does not hold.
    # @api private
    #: (Symbol key, Hash[Symbol, untyped]? held) -> untyped
    def self.nested_shape_keyword(key, held)
      nested_shape_field(SHAPE_PARTS.fetch(key), held)
    end

    # Returns the paragraphs of the text of a shape in the form of the entries of
    # +paragraphs:+. A shape without +text_paragraphs+ has one, whose settings it holds as
    # keywords of its own. An entry has its runs, or its text and font.
    #
    # @param text [String, nil] The text of the shape.
    # @param held [Hash{Symbol => Object}] The other keywords the shape holds.
    # @return [Array<Hash{Symbol => Object}>] Empty for a shape without a text.
    # @api private
    #: (String? text, Hash[Symbol, untyped] held) -> Array[Hash[Symbol, untyped]]
    def self.nested_shape_paragraphs(text, held)
      names = replaced_shape_keywords(%i[font paragraph end_paragraph_font])
      entries = held[:text_paragraphs]
      entries ||= text ? [held.slice(*names).transform_keys { |name| name.name.delete_prefix("text_").to_sym }.merge(text: text)] : []
      entries.map do |entry|
        entry = entry[:runs] ? entry.except(:text, :font) : { text: "" }.merge(entry.compact)
        nested_shape_part(entry, SHAPE_PARAGRAPHS)
      end
    end

    # Returns a part a shape holds in the form of its nested keyword, the inverse of
    # {shape_part}, without the keys the part does not hold.
    #
    # @param held [Hash] The part, or the holder of a part whose keys the holder holds itself.
    # @param fields [Hash{Symbol => Array}] The keys of the part, as {shape_part} takes them.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (untyped held, Hash[Symbol, Array[untyped]] fields) -> Hash[Symbol, untyped]
    def self.nested_shape_part(held, fields)
      fields.transform_values { |field| nested_shape_field(field, held) }.compact
    end

    # @api private
    #: (Array[untyped] field, untyped held) -> untyped
    def self.nested_shape_field(field, held)
      name, kind, argument = field
      value = Array(name).reduce(held) { |inner, key| inner[key] if inner }
      nested_shape_value(kind, argument, value) unless value.nil?
    end

    # Returns a value a shape holds in the form of its nested keyword, the inverse of
    # {shape_value}. A list without an item and a part without a key are nil, except for an
    # effect, and so is a part that is held as false, which the writer does not write.
    #
    # @api private
    #: (Symbol kind, untyped argument, untyped value) -> untyped
    def self.nested_shape_value(kind, argument, value)
      case kind
      when :flag then ![false, 0].include?(value)
      when :bool then value ? true : false
      when :mark then true if value
      when :text_points then value.is_a?(Numeric) ? value.fdiv(100) : value
      when :enum then Elements::Enums.from_xml(argument, value)
      when :number then Elements::DrawingUnits.from_ooxml(value, argument.fetch(1))
      when :list then nested_shape_list(value, argument) if value
      when :part then nested_shape_hash(value, argument) if value
      when :string, :integer then value
      else public_send(:"nested_#{kind}", value) if value
      end
    end

    # @api private
    #: (untyped value, Hash[Symbol, Array[untyped]] fields) -> Hash[Symbol, untyped]?
    def self.nested_shape_hash(value, fields)
      part = nested_shape_part(value, fields)
      part unless part.empty? && !SHAPE_EFFECT_PARTS.include?(fields)
    end

    # @api private
    #: (untyped values, Hash[Symbol, Array[untyped]] fields) -> Array[Hash[Symbol, untyped]]?
    def self.nested_shape_list(values, fields)
      values.map { |value| nested_shape_part(value.to_h, fields) } if values.any?
    end

    # @api private
    #: (untyped color) -> Elements::DrawingColor?
    def self.nested_shape_held_color(color)
      Elements::DrawingColor.from_ooxml(color)
    end

    # @api private
    #: (untyped effect) -> Elements::DrawingColor?
    def self.nested_shape_effect_color(effect)
      Elements::DrawingColor.from_ooxml(effect[:color], alpha: effect[:alpha])
    end

    # @api private
    #: (untyped font) -> Elements::DrawingLine?
    def self.nested_shape_font_line(font)
      Elements::DrawingLine.from_ooxml(color: font[:line_color], **SHAPE_FONT_LINE_NAMES.transform_values { |name| font[name] })
    end

    # The spacing the writer writes: points take the place of percent.
    #
    # @api private
    #: (untyped spacing) -> Hash[Symbol, untyped]?
    def self.nested_shape_spacing(spacing)
      nested = nested_shape_hash(spacing, SHAPE_SPACING)
      nested&.except(*nested.keys.map { |key| :"#{key}_percent" })
    end

    # The bullet the writer writes: the type with the keys that belong to it, and the color,
    # the size, and the font.
    #
    # @api private
    #: (untyped bullet) -> Hash[Symbol, untyped]?
    def self.nested_shape_bullet(bullet)
      nested_shape_hash(shape_typed_part(bullet, SHAPE_BULLET_KEYS), SHAPE_BULLET)
    end

    # The autofit the writer writes, which a shape holds as a type or as a Hash with one.
    #
    # @api private
    #: (untyped autofit) -> Hash[Symbol, untyped]?
    def self.nested_shape_autofit(autofit)
      nested_shape_hash(shape_typed_part(autofit.is_a?(Hash) ? autofit : { type: autofit }, SHAPE_AUTOFIT_KEYS), SHAPE_AUTOFIT)
    end

    # Returns +part+ without the keys that belong to another type than its own, and without its
    # type when it is not a key of +keys+.
    #
    # @api private
    #: (untyped part, Hash[String, Array[Symbol]] keys) -> Hash[Symbol, untyped]
    def self.shape_typed_part(part, keys)
      part.except(*(keys.values.flatten - keys[part[:type]].to_a))
    end

    # Returns the +line:+ of a shape as a shape holds it: +no_line+, or the color as
    # {shape_color} returns it with +line_width+ in EMU, +line_dash+, +line_cap+,
    # +line_compound+, +line_align+, and +line_join+ as OOXML tokens, +line_custom_dash+ and
    # +line_miter_limit+ in thousandths of a percent, and +head_end+ and +tail_end+.
    #
    # @param value [Hash, Elements::DrawingLine] The value of the keyword.
    # @param context [String] What takes the keyword, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If {drawing_line} rejects +value+.
    # @api private
    #: (untyped value, String context) -> Hash[Symbol, untyped]
    def self.shape_line(value, context)
      line = drawing_line(value, [:line], context)
      return { no_line: true } if line.key?(:none)

      held = line.slice(*SHAPE_LINE_NAMES.keys).transform_keys(SHAPE_LINE_NAMES)
      line.key?(:color) ? held.update(shape_color(line.fetch(:color), SHAPE_LINE_COLOR)) : held
    end

    # Returns the +fill:+ of a shape as a shape holds it: +no_fill+, the color as {shape_color}
    # returns it, +gradient_fill+, or +pattern_fill+, the colors of a gradient and of a pattern
    # as {held_drawing_color} returns them.
    #
    # @param value [Hash, Elements::DrawingFill] The value of the keyword.
    # @param context [String] What takes the keyword, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If {drawing_fill} rejects +value+, or a color of a gradient or of a
    #   pattern is an RGB color with an alpha or transforms, which a shape cannot hold there yet.
    # @api private
    #: (untyped value, String context) -> Hash[Symbol, untyped]
    def self.shape_fill(value, context)
      fill = drawing_fill(value, [:fill], context)
      if fill.key?(:color) then shape_color(fill.fetch(:color), SHAPE_FILL_COLOR)
      elsif fill.key?(:gradient) then { gradient_fill: shape_gradient(fill.fetch(:gradient), context) }
      elsif fill.key?(:pattern) then { pattern_fill: shape_pattern(fill.fetch(:pattern), context) }
      else fill.transform_keys(none: :no_fill)
      end
    end

    # Returns a color that {drawing_color} returned as a shape holds the color of its fill or
    # of its line: the color under the first of +names+ as <tt>"RRGGBB"</tt> or
    # <tt>{ scheme: }</tt>, its alpha under the second, and its transforms under the third.
    #
    # @api private
    #: (Hash[Symbol, untyped] color, Array[Symbol] names) -> Hash[Symbol, untyped]
    def self.shape_color(color, names)
      held = [color.fetch(:rgb) { color.slice(:scheme) }, color[:alpha], color[:transforms]]
      names.zip(held).to_h.compact
    end

    # @api private
    #: (Hash[Symbol, untyped] gradient, String context) -> Hash[Symbol, untyped]
    def self.shape_gradient(gradient, context)
      stops = gradient.fetch(:stops).map do |stop|
        stop.merge(color: held_drawing_color(stop.fetch(:color), [:fill, :gradient, [:stops], :color], context))
      end
      gradient.merge(stops: stops)
    end

    # @api private
    #: (Hash[Symbol, untyped] pattern, String context) -> Hash[Symbol, untyped]
    def self.shape_pattern(pattern, context)
      colors = DRAWING_PATTERN_COLORS.invert
      pattern.to_h do |key, item|
        [key, colors.key?(key) ? held_drawing_color(item, [:fill, :pattern, colors.fetch(key)], context) : item]
      end
    end

    # Normalizes color fields inside a chart sub-hash (axis, title, legend, plot_area, chart_space, wall) in-place.
    #
    # @api private
    #: (untyped obj, String context) -> untyped
    def self.normalize_drawing_box_colors!(obj, context)
      normalize_drawing_colors(obj, { fill_color: "#{context} fill_color", line_color: "#{context} line_color", font: { color: "#{context} font color" } })
    end

    # Normalizes color fields inside a chart series hash.
    #
    # @api private
    #: (untyped series) -> untyped
    def self.normalize_chart_series_colors!(series)
      normalize_drawing_colors(series, CHART_SERIES_COLORS)
    end

    # Validates the enums of a chart legend and that it is what {Elements::ChartLegend} takes:
    # a Hash of its keywords with entries and a layout of theirs, the value object, false for a
    # chart without a legend, or nil.
    #
    # @api private
    # @raise [ArgumentError] If an enum is not a canonical Symbol, the legend is of another kind,
    #   or it, an entry, or the layout has an unknown key.
    #: (untyped legend) -> untyped
    def self.validate_chart_legend!(legend)
      validate_nested_enums!(legend, CHART_LEGEND_ENUMS)
      Elements::MetadataRecord.part(Elements::ChartLegend, :legend, legend, removable: true)
      legend
    end

    # Validates nested chart data label enums.
    #
    # @api private
    #: (untyped data_labels) -> untyped
    def self.validate_chart_data_labels!(data_labels)
      validate_nested_enums!(data_labels, CHART_DATA_LABELS_ENUMS)
    end

    # Validates nested chart axis enums.
    #
    # @api private
    #: (untyped axis) -> untyped
    def self.validate_chart_axis!(axis)
      validate_nested_enums!(axis, CHART_AXIS_ENUMS)
    end

    # Validates nested chart trendline enums.
    #
    # @api private
    #: (untyped trendline) -> untyped
    def self.validate_chart_trendline!(trendline)
      validate_nested_enums!(trendline, CHART_TRENDLINE_ENUMS)
    end

    # Validates nested chart marker enums.
    #
    # @api private
    #: (untyped marker) -> untyped
    def self.validate_chart_marker!(marker)
      validate_nested_enums!(marker, CHART_MARKER_ENUMS)
    end

    # Validates nested chart series enums.
    #
    # @api private
    #: (untyped series) -> untyped
    def self.validate_chart_series!(series)
      validate_nested_enums!(series, CHART_SERIES_ENUMS)
    end

    # Validates all flat and nested chart enum options.
    #
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.validate_chart_options!(opts)
      validate_nested_enums!(opts, CHART_OPTION_ENUMS)
      validate_chart_legend!(opts[:legend])
      opts.to_h do |key, value|
        [key, case key
              when *CHART_COLOR_KEYS then normalize_drawing_color!(value, context: "chart #{key}")
              when *CHART_BOX_KEYS then normalize_drawing_box_colors!(value, "chart #{key}")
              when :title_font then normalize_drawing_colors(value, { color: "chart title_font color" })
              when :series then normalize_chart_series_colors!(value)
              else value
              end]
      end
    end

    # Warns for the line options of a chart that 0.4.0 rejects, as {warn_line_tokens} describes.
    #
    # @param options [Hash] Chart options that have passed {validate_chart_options!}.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] options) -> void
    def self.warn_chart_line_tokens(options)
      warn_line_tokens(options, CHART_OPTION_ENUMS)
    end

    # The types of a chart with vertical bars, by the type that takes a direction.
    COLUMN_TYPES = { bar: :column, bar3d: :column3d }.freeze
    private_constant :COLUMN_TYPES

    # Warns about a chart of type +:bar+ or +:bar3d+ whose direction is left out, because 0.4.0 changes what it writes.
    #
    # @param options [Hash] Chart options under the names the 0.3 series stores.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] options) -> void
    def self.warn_bar_chart_without_direction(options)
      type = options[:type]
      column = COLUMN_TYPES[type]
      return unless column && options[:bar_dir].nil?

      Deprecation.warn("chart type #{type.inspect} without bar_direction: writes vertical bars, and will write horizontal bars in version 0.4.0. " \
                       "Use type #{column.inspect} for vertical bars, or pass bar_direction: :bar to chart for horizontal bars.", uplevel: nil)
    end

    # Returns the keywords given to +chart+ under the names the 0.3 series stores, checked against
    # the keywords of a chart, with the +line:+ and the +fill:+ of each part as
    # {chart_part_drawing} returns them and each enumeration value and color checked. Warns where
    # the caller gave a keyword that 0.4.0 rejects, as {rename_keywords} and {warn_chart_part} describe.
    #
    # @param options [Hash{Symbol => Object}] The keywords given to +chart+.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown or a value is not one the keyword takes.
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.chart_keywords(options)
      renamed = validate_allowed_keywords(options, allowed: CHART_KEYS, context: "chart", changes: CHART_KEYWORDS)
      warn_chart_part(:chart, renamed, "chart")
      held_chart_drawing(renamed)
    end

    # Returns the keywords of a chart with the +line:+ and the +fill:+ of each part as
    # {chart_part_drawing} returns them, and each enumeration value and color checked. The
    # builders call this again with what the block of +chart+ set.
    #
    # @param options [Hash{Symbol => Object}] The keywords of a chart, under the names the 0.3
    #   series stores.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] As {check_chart_drawing_twins!}, {chart_part_drawing}, and
    #   {validate_chart_options!} describe.
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.held_chart_drawing(options)
      check_chart_drawing_twins!(options)
      validate_chart_options!(chart_part_drawing(:chart, options, []))
    end

    # Warns for each keyword in a part of a chart that is not written to the file, in the part
    # and in the parts inside it. 0.4.0 rejects such a keyword.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param value [Object] The value of the keyword that gives the part, under the names the 0.3
    #   series stores; a value that is neither a Hash nor an Array of Hashes has no keywords.
    # @param context [String] What takes the part, for the warnings.
    # @param old [Boolean] Whether to warn for the keywords that 0.4.0 rejects and that are
    #   written until then, which is not done for the names that a loaded chart has.
    # @return [void]
    # @api private
    #: (Symbol kind, untyped value, String context, ?old: bool) -> void
    def self.warn_chart_part(kind, value, context, old: true)
      if value.is_a?(Array)
        value.each { |item| warn_chart_part(kind, item, context, old: old) }
      elsif value.is_a?(Hash)
        spec = CHART_PARTS.fetch(kind)
        old &&= !(kind.equal?(:series) && read_part?(value, CHART_SERIES_KEYWORDS))
        taken = spec.fetch(:taken)
        parts = spec.fetch(:parts)
        value.each do |key, item|
          replacement = spec.fetch(:old)[key]
          if replacement && !(key.equal?(:fill) && chart_fill?(item))
            warn_deprecated_keyword(key, replacement, context) if old
          elsif spec.fetch(:hashes).key?(key) && !written_chart_value?(key, item)
            warn_unwritten_keyword(key, spec.fetch(:hashes).fetch(key), context)
          elsif !(taken.nil? || taken.include?(key))
            warn_unwritten_keyword(key, spec.fetch(:misplaced)[key], context)
          end
          warn_chart_part(parts.fetch(key), item, "#{context} #{chart_part_name(key)}", old: old) if parts.key?(key)
        end
      end
    end

    # Returns the name that 0.4.0 gives to a keyword of a chart or of its parts that is stored under
    # another name, for messages, and any other keyword as it is.
    #
    # @api private
    #: (untyped key) -> untyped
    def self.chart_part_name(key)
      CHART_KEYWORD_NAMES.fetch(key, key)
    end

    # Returns +value+, a part of a chart given to a setter of +ChartBuilder+, after the warnings
    # of {warn_chart_part} and the checks of {chart_part} and {chart_part_drawing}. The builder
    # keeps the part as it was given, which is what its readers return; +chart+ converts it.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param value [Object] The part, under the names the 0.3 series stores.
    # @param setter [String] The setter that takes the part, for the warnings.
    # @param path [Array<Symbol>] The keywords that lead to the part in +chart+, for the messages of the errors.
    # @return [Object]
    # @raise [ArgumentError] As {chart_part} and {chart_part_drawing} describe.
    # @api private
    #: (Symbol kind, untyped value, String setter, Array[Symbol] path) -> untyped
    def self.checked_chart_part(kind, value, setter, path)
      check_chart_shapes!(kind, value, chart_context(path))
      warn_chart_part(kind, value, setter)
      chart_part(kind, value, chart_context(path))
      chart_part_drawing(kind, value, path)
      value
    end

    # Returns a part of a chart with the +line:+ and the +fill:+ of the part, and of the parts
    # inside it, as the flat keywords the 0.3 series stores (+line_color+, +line_width+,
    # +fill_color+, +no_fill+, ...), which the writer reads. A part that was converted is
    # returned as it is.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param value [Object] The value of the keyword that gives the part; a value that is neither
    #   a Hash nor an Array of Hashes is returned as it is.
    # @param path [Array<Symbol, Array<Symbol>>] The keys that lead to the part, as {drawing_line} takes them.
    # @return [Object]
    # @raise [ArgumentError] If {drawing_line} or {drawing_fill} rejects a value, a key is one
    #   the part cannot write yet, +fill:+ is given to a part without a fill, or +line:+ or
    #   +fill:+ is given together with a flat keyword it replaces.
    # @api private
    #: (Symbol kind, untyped value, Array[untyped] path) -> untyped
    def self.chart_part_drawing(kind, value, path)
      return value.map { |item| chart_part_drawing(kind, item, path) } if value.is_a?(Array)
      return value unless value.is_a?(Hash)

      spec = CHART_PARTS.fetch(kind)
      parts = spec.fetch(:parts)
      value = short_chart_keys(value, spec.fetch(:short), path) if spec.key?(:short)
      held = value.to_h do |key, item|
        name = chart_part_name(key)
        [key, if parts.key?(key)
                chart_part_drawing(parts.fetch(key), item, path + [item.is_a?(Array) ? [name] : name])
              else
                item
              end]
      end
      held_chart_fill(held_chart_line(held, spec.fetch(:line), path), spec.fetch(:fill), path)
    end

    # Returns +value+, the +line:+ or the +fill:+ of a chart series, with the keys of +names+,
    # which the setters of +ChartBuilder::SeriesBuilder+ take too, under the keys that 0.4.0 keeps.
    # +line_miter_limit+ is in thousandths of a percent and +miter_limit+ in percent.
    #
    # @raise [ArgumentError] If a key is given under both names.
    # @api private
    #: (Hash[untyped, untyped] value, Hash[Symbol, Symbol] names, Array[untyped] path) -> Hash[untyped, untyped]
    def self.short_chart_keys(value, names, path)
      value.to_h do |key, item|
        name = names[key]
        next [key, item] unless name
        raise ArgumentError, "#{chart_context(path)} takes #{name.inspect} or #{key.inspect}, not both" if value.key?(name)

        [name, key.equal?(:line_miter_limit) && item.is_a?(Numeric) ? item / 1000.0 : item]
      end
    end

    # Returns the series of a chart with the +marker:+ of each, and of its data points, as
    # {held_chart_marker} returns it. A series of a type that has no marker in the file, such as
    # +:column+, is returned without its +marker:+, after a warning; its data points have one.
    #
    # @param value [Object] The value of +series:+, converted by {chart_part_drawing}; a value
    #   that is neither a Hash nor an Array of Hashes is returned as it is.
    # @param chart_type [Symbol, String, nil] The type of the chart.
    # @api private
    #: (untyped value, (Symbol | String)? chart_type) -> untyped
    def self.held_chart_markers(value, chart_type)
      return value.map { |series| held_chart_markers(series, chart_type) } if value.is_a?(Array)
      return value unless value.is_a?(Hash)

      held = held_chart_marker(value, "chart series")
      points = value[:data_points]
      held = held.merge(data_points: points.map { |point| point.is_a?(Hash) ? held_chart_marker(point, "chart series data_points") : point }) if points.is_a?(Array)
      type = value[:type] || (value[:chart_type] if chart_type.equal?(:combo)) || chart_type || :bar
      marker = value[:marker]
      return held if CHART_MARKER_TYPES.include?(type) || !marker.is_a?(Hash) || marker.empty?

      warn_unwritten_keyword(:marker, nil, "a series of type #{type.inspect}")
      held.except(*CHART_MARKER_NAMES.values)
    end

    # Returns +part+, a series or a data point of a chart, with its +marker:+ as the flat
    # keywords the 0.3 series stores (+marker_symbol+, +marker_fill+, +marker_line_color+, ...).
    # A key of the marker that is not written is left out, and a +marker:+ that is not a Hash stays.
    #
    # @raise [ArgumentError] If +marker:+ is given together with a keyword it replaces.
    # @api private
    #: (Hash[untyped, untyped] part, String context) -> Hash[untyped, untyped]
    def self.held_chart_marker(part, context)
      marker = part[:marker]
      return part unless marker.is_a?(Hash)

      old = (CHART_MARKER_NAMES.values & part.keys).first
      raise ArgumentError, "#{context} takes :marker or #{old.inspect}, not both" if old

      held = marker.slice(*CHART_MARKER_NAMES.keys).to_h { |key, item| [CHART_MARKER_NAMES.fetch(key), item] }
      part.except(:marker).merge(normalize_drawing_colors(held, { marker_fill: "chart marker fill", marker_line_color: "chart marker line_color" }))
    end

    # Returns +part+ with its +line:+ as the flat keywords that +profile+ names.
    #
    # @api private
    #: (Hash[untyped, untyped] part, Hash[Symbol, untyped]? profile, Array[untyped] path) -> Hash[untyped, untyped]
    def self.held_chart_line(part, profile, path)
      given = part[:line]
      return part if profile.nil? || given.nil? || (profile.fetch(:loose) && !chart_line?(given))

      names = profile.fetch(:names)
      old = (names.values & part.keys).first
      raise ArgumentError, "#{chart_context(path)} takes :line or #{old.inspect}, not both" if old

      line = drawing_line(given, path + [:line], "chart")
      unavailable = (line.keys - names.keys - [:width_points]).first
      raise ArgumentError, unavailable_chart_key([*path, :line, unavailable], names) if unavailable
      raise ArgumentError, "#{drawing_label([*path, :line, :width], "chart")} is not available without color: or dash: for that part yet" if !profile.fetch(:alone) && line.key?(:width) && !line.key?(:color) && !line.key?(:dash)

      part.except(:line).merge(names.slice(*line.keys).to_h { |name, held| [held, held_chart_line_value(name, line, profile.fetch(:points), path)] })
    end

    # Returns the value of the key +name+ of +line+, which {drawing_line} returned, as a chart
    # part holds it: the color as {held_drawing_color} returns it, the width in points for a part
    # that stores points, and the canonical Symbol of a dash, a cap, or a join.
    #
    # @api private
    #: (Symbol name, Hash[Symbol, untyped] line, bool points, Array[untyped] path) -> untyped
    def self.held_chart_line_value(name, line, points, path)
      case name
      when :color then held_drawing_color(line.fetch(:color), [*path, :line, :color], "chart")
      when :width then line.fetch(points ? :width_points : :width)
      when :dash, :cap, :join then Elements::Enums.from_xml(:"line_#{name}", line.fetch(name))
      else line.fetch(name)
      end
    end

    # Returns +part+ with its +fill:+ as the flat keywords that +profile+ names. A color given
    # directly as +fill:+, which the plot area, the chart space, and an axis take, stays.
    #
    # @api private
    #: (Hash[untyped, untyped] part, (Hash[Symbol, untyped] | false)? profile, Array[untyped] path) -> Hash[untyped, untyped]
    def self.held_chart_fill(part, profile, path)
      given = part[:fill]
      return part if profile.nil? || given.nil?
      raise ArgumentError, "#{drawing_label([*path, :fill], "chart")} is not a keyword of that part, which has no fill" unless profile
      return part unless chart_fill?(given)

      names = profile.fetch(:names)
      old = (names.values & part.except(:fill).keys).first
      raise ArgumentError, "#{chart_context(path)} takes :fill or #{old.inspect}, not both" if old

      fill = drawing_fill(given, [*path, :fill], "chart")
      unavailable = (fill.keys - names.keys).first
      raise ArgumentError, unavailable_chart_key([*path, :fill, unavailable], names) if unavailable

      held = fill.to_h { |name, item| [names.fetch(name), name.equal?(:color) ? held_drawing_color(item, [*path, :fill, :color], "chart") : item] }
      part.except(:fill).merge(held)
    end

    # Whether +value+ is the nested +fill:+ of a chart part and not a color given directly: an
    # {Elements::DrawingFill}, or a Hash that is not a scheme color.
    #
    # @api private
    #: (untyped value) -> bool
    def self.chart_fill?(value)
      value.is_a?(Elements::DrawingFill) || (value.is_a?(Hash) && !value.key?(:scheme))
    end

    # Whether +value+ is the nested +line:+ of a chart part: an {Elements::DrawingLine} or a Hash.
    #
    # @api private
    #: (untyped value) -> bool
    def self.chart_line?(value)
      value.is_a?(Elements::DrawingLine) || value.is_a?(Hash)
    end

    # Whether +value+, given as +key+ to a series or a data point of a chart, is of a kind that is
    # written: a +line:+ as {chart_line?} and a +fill:+ as {chart_fill?} describe, a Hash for
    # +marker:+, and nil, which stands for a keyword that is not given.
    #
    # @api private
    #: (Symbol key, untyped value) -> bool
    def self.written_chart_value?(key, value)
      case key
      when :line then value.nil? || chart_line?(value)
      when :fill then value.nil? || chart_fill?(value)
      else value.nil? || value.is_a?(Hash)
      end
    end

    # The message for a key of +line:+ or +fill:+ that a chart part cannot write yet, with the
    # keys that the part takes when there are any.
    #
    # @api private
    #: (Array[untyped] path, Hash[Symbol, Symbol] names) -> String
    def self.unavailable_chart_key(path, names)
      taken = "; that part takes #{names.keys.map { |name| "#{name}:" }.join(", ")}" unless names.empty?
      "#{drawing_label(path, "chart")} is not available for that part yet#{taken}"
    end

    # What takes the part at +path+ in a message: "chart", then the keywords that lead to the part.
    #
    # @api private
    #: (Array[untyped] path) -> String
    def self.chart_context(path)
      ["chart", *path].join(" ")
    end

    # Raises for a flat keyword of +chart+ that gives the line or the fill of a part when the
    # Hash of the part gives +line:+ or +fill:+ too.
    #
    # @param options [Hash{Symbol => Object}] The keywords of a chart.
    # @return [void]
    # @raise [ArgumentError] If both are given.
    # @api private
    #: (Hash[Symbol, untyped] options) -> void
    def self.check_chart_drawing_twins!(options)
      CHART_FLAT_DRAWING.each do |path, key, flat|
        next unless options.key?(flat)

        part = path.reduce(options) { |held, name| held[name] if held.is_a?(Hash) }
        next unless part.is_a?(Hash) && (key.equal?(:line) ? part.key?(:line) : chart_fill?(part[:fill]))

        raise ArgumentError, "chart takes #{key_path([*path, key])} or #{flat.inspect}, not both"
      end
    end

    # Warns that the keyword +key+ of +context+ is not written to the file and is rejected from
    # 0.4.0, and names the keyword +written+ that is written in its place when there is one.
    #
    # @api private
    #: (untyped key, String? written, String context) -> nil
    def self.warn_unwritten_keyword(key, written, context)
      hint = "; use #{written}" if written
      Deprecation.warn("keyword #{key.inspect} for #{context} is not written to the file#{hint}. It will be rejected in version 0.4.0.", uplevel: nil)
    end

    # The texts of a header or footer that Excel shows only with a flag, by the flag.
    HEADER_FOOTER_FLAGS = Ractor.make_shareable({ different_first: %i[first_header first_footer], different_odd_even: %i[even_header even_footer] })
    private_constant :HEADER_FOOTER_FLAGS

    # Warns for the texts of the first page and of even pages that are given without the flag they need.
    # A flag that is given as false is meant, as is a {Elements::HeaderFooter}, which may be one that was read.
    #
    # @param held [Hash{Symbol => Object}] The options of the header and footer so far.
    # @param given [Hash, Elements::HeaderFooter, nil] What was given last.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] held, untyped given) -> void
    def self.warn_unshown_header_footer(held, given)
      return if given.is_a?(Elements::HeaderFooter)

      HEADER_FOOTER_FLAGS.each do |flag, texts|
        unshown = held[flag].nil? ? texts.select { |key| held[key] } : []
        next if unshown.empty?

        Deprecation.warn("header_footer #{unshown.map { |key| "#{key}:" }.join(" and ")} without #{flag}: true is not shown by Excel. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
      end
    end

    # Returns the keywords of a chart as a chart holds them, with its parts as {chart_part}
    # returns them. The builders call this with the keywords of +chart+, and again with those
    # and what its block set; what it returns it takes again without a change.
    #
    # @param options [Hash{Symbol => Object}] The keywords of a chart, under the names the 0.3
    #   series stores.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] As {held_chart_series} and {held_chart_marker} describe.
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.held_chart_keywords(options)
      options = own_value(options)
      check_chart_shapes!(:chart, options, "chart")
      held = chart_part(:chart, options, "chart")
      held.key?(:series) ? held.merge(series: held_chart_markers(chart_series_list(held.fetch(:series)), held[:type])) : held
    end

    # Returns the keywords given to new or with of a value object as the object holds them, for
    # {Elements::OptionKeywords}, and warns for each one that is not written.
    #
    # @param klass [Class] The value object class.
    # @param given [Hash{Symbol => Object}] The keywords.
    # @param held [Hash{Symbol => Object}] What the object holds that with was called on.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (Class klass, Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.held_object_options(klass, given, held)
      kind = klass.const_get(:OPTIONS_OF)
      warn_object_options(klass, OBJECT_OPTIONS.fetch(kind), given, held)
      case kind
      when :chart then held_chart_changes(given, held)
      when :pivot_table then held_pivot_changes(given, held)
      when :conditional_format then held_rule_changes(given, held)
      else given
      end
    end

    # Returns the keywords given to {Elements::PivotTable} as a pivot table holds them, which is
    # what +pivot_table+ of a builder stores for them.
    #
    # @api private
    #: (Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.held_pivot_changes(given, held)
      changes = given.dup
      changes[:data_fields] = changes[:data_fields].map { |field| pivot_data_field(field) } if changes[:data_fields].is_a?(Array) && !held.empty?
      # The attribute is written, also where the option was read next to it.
      changes[:column_grand_totals] = changes[:col_grand_totals] if changes.key?(:col_grand_totals) && !changes.key?(:column_grand_totals)
      changes[:first_data_col] = changes.delete(:first_data_column) if changes.key?(:first_data_column)
      # A pivot table of a builder holds its place under both names, and the writer takes the second one.
      { ref: :destination, destination: :ref }.each do |name, other|
        changes[other] = changes[name] if given.key?(name) && !given.key?(other) && held.key?(other)
      end
      if changes.key?(:style_info)
        raise ArgumentError, "Elements::PivotTable takes :style_info or :pivot_table_style, not both" if changes.key?(:pivot_table_style)

        changes[:pivot_table_style] = changes.delete(:style_info)
      end
      return changes unless changes.key?(:pivot_table_style)

      # A new style replaces the flags that were given as attributes before.
      changes = { **PIVOT_STYLE_ATTRIBUTES.transform_values { nil }, **changes }
      problem = nil
      begin
        changes[:pivot_table_style] = normalize_pivot_table_style(changes[:pivot_table_style])
      rescue ArgumentError => e
        problem = e.message
      end
      warn_unwritten_value(problem) if problem
      changes
    end

    # The attributes of a pivot table that are flags of its style, with the names that the style has for them.
    PIVOT_STYLE_ATTRIBUTES = {
      show_row_headers: :show_row_headers, show_column_headers: :show_col_headers, show_row_stripes: :show_row_stripes, show_column_stripes: :show_col_stripes
    }.freeze
    private_constant :PIVOT_STYLE_ATTRIBUTES

    # Returns the style of a pivot table as a value object, from the style and the flags that it holds, or nil.
    #
    # @api private
    #: (untyped style, Hash[Symbol, untyped] pivot_table) -> Elements::PivotTableStyleInfo?
    def self.pivot_style_info(style, pivot_table)
      held = case style
             when String then { name: style }
             when Hash then style.slice(*PIVOT_TABLE_STYLE_KEYS)
             end
      flags = pivot_style_flags(pivot_table)
      return if held.nil? && flags.empty?

      Elements::PivotTableStyleInfo.new(**{ **held.to_h, **flags }.transform_keys(PIVOT_TABLE_STYLE_KEYWORDS.fetch(:renames).invert))
    end

    # Returns the flags of the style that +pivot_table+ has as attributes, under the names of the style.
    #
    # @api private
    #: (Hash[Symbol, untyped] pivot_table) -> Hash[Symbol, untyped]
    def self.pivot_style_flags(pivot_table)
      PIVOT_STYLE_ATTRIBUTES.filter_map { |attribute, flag| [flag, pivot_table[attribute]] unless pivot_table[attribute].nil? }.to_h
    end

    # Returns a data field as a pivot table holds it, for one given by its name or its index.
    #
    # @api private
    #: (untyped field) -> untyped
    def self.pivot_data_field(field)
      case field
      when Integer, String, Symbol then { field: field }
      else field
      end
    end

    # Returns the keywords given to {Elements::ConditionalFormat} with the formula, and the operator
    # of a rule on a text, that follow from them. Excel evaluates the formula of such a rule and not
    # its text, so one that was made from the rule is made again, and one that differs is kept.
    #
    # @api private
    #: (Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.held_rule_changes(given, held)
      given = held_visual_changes(Elements::FormulaValues.held(Elements::ConditionalFormat, given), held)
      return given if held.empty? || given.key?(:formulas) || !%i[type text sqref].intersect?(given.keys)

      made = made_rule_formula(held)
      return given unless made && made[:formulas] == held[:formulas]

      made_rule_formula({ **held, **given, operator: given[:operator] })&.merge(given) || given
    end

    # Returns the keywords of a rule with a new color scale, data bar, or icon set in it as
    # +conditional_format+ of a builder holds it, and with the thresholds that fit a new number of
    # colors or icons unless they are given too. What the builder raises for is held as it is after a warning.
    #
    # @api private
    #: (Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.held_visual_changes(given, held)
      VISUAL_RULE_TYPES.reduce(given) do |changed, type|
        next changed if !given[type] || given[type] == held[type]

        problem = nil
        part = begin
          held_visual_part(type, given[type], held[type] || {})
        rescue ArgumentError => e
          problem = e.message
          given[type]
        end
        # A warning from the rescue clause would name a line of this library.
        problem ? warn_unwritten_value(problem) : warn_incomplete_rule("conditional format", mismatched_cfvo(type, part))
        { **changed, type => part }
      end
    end

    # @api private
    #: (Symbol type, untyped part, Hash[Symbol, untyped] before) -> Hash[Symbol, untyped]
    def self.held_visual_part(type, part, before)
      # The Hash of a loaded rule names its icons as icon_set:, which the builders take as icon_style:.
      part = { icon_style: part[:icon_set], **part.except(:icon_set) } if part.is_a?(Hash) && part[:icon_set] && part[:icon_set] == before[:icon_set]
      convert = lambda do |value|
        case type
        when :color_scale then normalize_color_scale(value, nil, warn: false)
        when :data_bar then normalize_data_bar(value, warn: false)
        else normalize_icon_set(value, nil, warn: false)
        end
      end
      made = convert.call(part)
      made[:cfvo] && part[:cfvo] == before[:cfvo] && mismatched_cfvo(type, made) ? convert.call(part.except(:cfvo)) : made
    end

    # @api private
    #: (Hash[Symbol, untyped] rule) -> Hash[Symbol, untyped]?
    def self.made_rule_formula(rule)
      sqref = rule[:sqref].to_s
      rule_formula(rule.except(:formulas), sqref) if sqref.split.any? && sqref.split.all? { |ref| parse_merge_bounds(ref) }
    end

    # @api private
    #: (Class klass, Hash[Symbol, untyped] options, Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> void
    def self.warn_object_options(klass, options, given, held)
      unwritten = options.fetch(:unwritten)
      known = klass.const_get(:ALLOWED_KEYWORDS) | options.fetch(:known)
      known |= klass.const_get(:RENAMED_ATTRIBUTES).keys if klass.const_defined?(:RENAMED_ATTRIBUTES)
      given.each do |key, value|
        next if value.nil? || (held.key?(key) && held[key] == value)

        if unwritten.key?(key)
          name = klass.name.delete_prefix("Xlsxrb::")
          warn_unwritten_keyword(key, unwritten.fetch(key), held.empty? ? name : "#{name}#with") if options[:unread] || !held.empty?
        elsif !known.include?(key) && !klass::REMOVED_KEYWORDS.key?(key) && !(klass == Elements::Chart && key.start_with?(*CHART_FLAT_PREFIXES))
          suggestion = closest_name(key, known)
          Deprecation.warn("unknown keyword: #{key.inspect} for #{klass}#{suggestion ? "; did you mean #{suggestion.to_sym.inspect}?" : "."} It will be rejected in version 0.4.0.", uplevel: nil)
        end
      end
    end

    # Returns the keywords given to {Elements::Chart} as a chart holds them, which is what
    # +chart+ of a builder stores for them, and leaves out of the options of the chart, in
    # +options:+, those that a given part replaces. What is given as the chart has it is left as it is.
    #
    # @api private
    #: (Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.held_chart_changes(given, held)
      type = given.fetch(:type, held[:type])
      given = changed_chart_part(:chart, CHART_KEYWORDS, given, [held]) unless held.empty?
      changes = given.each_with_object({}) do |(key, value), changed|
        same = %i[legend options].include?(key) || (held.key?(key) && held[key] == value)
        same ? changed[key] = value : changed.update(held_chart_change(key, value, type))
      end
      return changes if held.empty?

      labels = held[:data_labels]
      if labels && changes.fetch(:data_labels, labels) == labels
        changes[:series] = unlabeled_series(changes[:series], held[:series]) if changes[:series] && held[:series]
      elsif labels && !changes.key?(:series)
        # A file repeats the data labels of the chart in each series that has none of its own.
        changes[:series] = held[:series]&.map { |series| series[:data_labels] == labels ? series.except(:data_labels) : series }
      end
      { options: held.except(*Elements::Chart.const_get(:ALLOWED_KEYWORDS)).reject { |key, _value| replaced_chart_option?(key, changes, held) }, **changes }
    end

    # Returns +series+ with +false+ for the data labels that were taken away from one of them, which
    # without it would show those of the chart.
    #
    # @api private
    #: (Array[Hash[Symbol, untyped]] series, Array[Hash[Symbol, untyped]] held) -> Array[Hash[Symbol, untyped]]
    def self.unlabeled_series(series, held)
      series.zip(held).map { |item, before| before && before[:data_labels] && item[:data_labels].nil? ? item.merge(data_labels: false) : item }
    end

    # Returns a part of a chart without what a new keyword in it replaces. The parts of a loaded chart hold
    # the names of the 0.3 series, so that a Hash of it to which +line:+ or +number_format:+ was
    # added has the +line_color+ or the +num_fmt+ of the file beside the new value. A value that
    # is not the one of the file is left in the part, where the two are refused together.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param changes [Hash] The keywords of the part whose names change, as {rename_keywords} takes them.
    # @param value [Object] The part, or an Array of parts.
    # @param held [Array<Hash>] The parts of this kind that the chart holds.
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] changes, untyped value, Array[Hash[Symbol, untyped]] held) -> untyped
    def self.changed_chart_part(kind, changes, value, held)
      return value.map { |item| changed_chart_part(kind, changes, item, held) } if value.is_a?(Array)
      return value unless value.is_a?(Hash)

      value = changed_series_parts(value, held) if kind.equal?(:series)
      replaced = value.keys.flat_map { |key| held.any? { |part| part.key?(key) } ? [] : stored_chart_names(kind, changes, key) }
      value = value.reject { |key, item| replaced.include?(key) && held.any? { |part| part.key?(key) && part[key] == item } }
      parts = CHART_PARTS.fetch(kind).fetch(:parts)
      value.to_h do |key, item|
        name = changes.fetch(:renames, {}).fetch(key, key)
        next [key, item] unless parts.key?(name)

        inner = held.flat_map { |part| part[name].is_a?(Array) ? part[name] : [part[name]] }.grep(Hash)
        [key, changed_chart_part(parts.fetch(name), changes.fetch(:nested, {}).fetch(name, {}), item, inner)]
      end
    end

    # Returns the names under which a part of a chart holds what its keyword +key+ gives.
    #
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] changes, Symbol key) -> Array[Symbol]
    def self.stored_chart_names(kind, changes, key)
      spec = CHART_PARTS.fetch(kind)
      case key
      when :line, :fill then (spec.fetch(key) || {}).fetch(:names, {}).values
      when :marker then spec.fetch(:parts).key?(key) ? CHART_MARKER_NAMES.values : []
      else changes.fetch(:renames, {}).values_at(key).compact
      end
    end

    # Returns a series without the older one of two keywords for the same part. A series of a file
    # holds its trendlines and its error bars under both +trendline+ and +trendlines+, and
    # +error_bars+ and +error_bars_list+, so that a new value under one stands beside the value
    # of the file under the other.
    #
    # @api private
    #: (Hash[Symbol, untyped] series, Array[Hash[Symbol, untyped]] held) -> Hash[Symbol, untyped]
    def self.changed_series_parts(series, held)
      CHART_SERIES_TWINS.reduce(series) do |changed, (one, list)|
        next changed unless series.key?(one) && series.key?(list)

        same = held.find { |before| before[list] == series[list] }
        next changed.except(one) unless same

        same[one] == series[one] ? changed : changed.except(list)
      end
    end

    # Returns one keyword given to {Elements::Chart} as {held_chart_changes} describes. A value that
    # +chart+ of a builder raises for is held as it is after a warning, since a value object takes any value until 0.4.0.
    #
    # @api private
    #: (Symbol key, untyped value, untyped type) -> Hash[Symbol, untyped]
    def self.held_chart_change(key, value, type)
      problem = nil
      part = begin
        converted_chart_keyword(key, value, type)
      rescue ArgumentError => e
        problem = e.message
        { key => value }
      end
      # A warning from the rescue clause would name a line of this library.
      problem ? warn_unwritten_value(problem) : warn_chart_values(part)
      part
    end

    # @api private
    #: (Symbol key, untyped value, untyped type) -> Hash[Symbol, untyped]
    def self.converted_chart_keyword(key, value, type)
      part = rename_keywords({ key => value }, CHART_KEYWORDS, "chart", warn: false)
      check_chart_shapes!(:chart, part, "chart")
      warn_chart_part(:chart, part, "chart", old: false)
      held_chart_keywords({ type: type, **chart_part_drawing(:chart, part, []) }).slice(*part.keys)
    end

    # Returns whether the option +key+, which a chart holds for a title, an axis, or an area
    # besides the Hash of that part, is not in force any more with +changes+.
    #
    # @api private
    #: (Symbol key, Hash[Symbol, untyped] changes, Hash[Symbol, untyped] held) -> bool
    def self.replaced_chart_option?(key, changes, held)
      other = CHART_OPTION_TWINS[key]
      return true if other && changes.key?(other)

      path, names = chart_option_place(key)
      part = path.first
      return false unless part && changes.key?(part) && !changes.key?(key)
      return true if changes[part].nil?

      before, after = [held, changes].map do |options|
        item = path.reduce(options) { |hash, name| hash[name] if hash.is_a?(Hash) }
        item.values_at(*names) if item.is_a?(Hash)
      end
      # A title given as a String keeps the font of the title it replaces.
      !after.nil? && before != after
    end

    # Returns where the Hash of a title, an axis, or an area holds what the option +key+ of a chart
    # gives: the keys that lead to the Hash, and the keywords in it that are replaced together, as
    # the color and the +none:+ of a fill are. Both are empty for an option of the chart itself.
    #
    # @api private
    #: (Symbol key) -> [Array[Symbol], Array[Symbol]]
    def self.chart_option_place(key)
      prefix = CHART_FLAT_PREFIXES.find { |start| key.start_with?(start) }
      return [[], []] unless prefix

      name = key.name.delete_prefix(prefix)
      path = [(CHART_AXIS_PREFIXES[prefix] || CHART_AREA_PREFIXES[prefix] || "title").to_sym]
      path << :title if path != [:title] && name.delete_prefix!("title_")
      [path, CHART_OPTION_GROUPS.find { |group| group.include?(name.to_sym) } || [name.to_sym, CHART_NESTED_NAMES.fetch(name, name).to_sym].uniq]
    end

    # Returns the value of +series:+ of a chart as a list: one series, a Hash, needs no Array.
    #
    # @raise [ArgumentError] If the value is neither a Hash nor a list.
    # @api private
    #: (untyped value) -> untyped
    def self.chart_series_list(value)
      return [value] if value.is_a?(Hash)
      return value if value.nil? || (value.is_a?(Enumerable) && value.all?(Hash))

      reject_value("chart series", "a Hash, or an Array of them for more than one series", value)
    end

    # Returns a part of a chart as a chart holds it: a Hash, or each Hash of an Array, with the
    # parts inside it converted in the same way, and a series as {held_chart_series} returns it.
    # A value that is neither is returned as it is.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param value [Object] The value of the keyword that gives the part, under the names the 0.3
    #   series stores.
    # @param context [String] What takes the part, for messages: +chart+ and the keywords that
    #   lead to the part.
    # @return [Object]
    # @raise [ArgumentError] As {held_chart_series} describes.
    # @api private
    #: (Symbol kind, untyped value, String context) -> untyped
    def self.chart_part(kind, value, context)
      return value.map { |item| chart_part(kind, item, context) } if value.is_a?(Array)
      return value unless value.is_a?(Hash)

      parts = CHART_PARTS.fetch(kind).fetch(:parts)
      held = value.to_h { |key, item| [key, parts.key?(key) ? chart_part(parts.fetch(key), item, "#{context} #{key}") : item] }
      kind.equal?(:series) ? held_chart_series(held, context) : held
    end

    # Raises for a part of a chart that is given as something its keywords cannot be read from,
    # in the part and in the parts inside it. Such a value has nothing to write.
    #
    # @param kind [Symbol] The kind of the part, a key of CHART_PARTS.
    # @param value [Object] The part; a value that is neither a Hash nor an Array is not looked into.
    # @param context [String] What takes the part, for the messages.
    # @return [void]
    # @raise [ArgumentError] As {check_chart_shape!} describes.
    # @api private
    #: (Symbol kind, untyped value, String context) -> void
    def self.check_chart_shapes!(kind, value, context)
      value.each { |item| check_chart_shapes!(kind, item, context) } if value.is_a?(Array)
      return unless value.is_a?(Hash)

      value.each { |key, font| reject_value("#{context} #{key}", "a Hash", font) if key.end_with?("_font") && font && !font.is_a?(Hash) }
      check_chart_units!(value, context)
      size = value[:font][:size] if value[:font].is_a?(Hash) && !CHART_TITLES.include?(kind)
      reject_value("#{context} font size", "a number", size) unless size.nil? || Elements::AttributeTypes.match?(:number, size)
      split = value[:cust_split]
      raise ArgumentError, "#{context} custom_split: takes an Array of the indexes of data points, got #{split.inspect}" if split && !split.is_a?(Array)

      parts = CHART_PARTS.fetch(kind).fetch(:parts)
      value.each do |key, item|
        part = parts[key] or next
        inner = "#{context} #{chart_part_name(key)}"
        check_chart_shape!(key, item, inner) if CHART_HASHES.include?(part)
        check_chart_shapes!(part, item, inner)
      end
    end

    # Raises for display units of an axis that are no name and no Hash.
    #
    # @api private
    #: (Hash[Symbol, untyped] axis, String context) -> void
    def self.check_chart_units!(axis, context)
      units = axis[:disp_units]
      return if !units || units.is_a?(Hash) || Elements::AttributeTypes.match?(:text, units)

      reject_value("#{context} #{chart_value_name(:disp_units)}", "a Symbol or a Hash", units)
    end

    # Raises unless +value+, a part of a chart given as +key+, is a Hash, or an Array of Hashes
    # for a keyword that takes a list. nil stands for a part that is not given, and so does false
    # except for the lists that the writer goes through as they are.
    #
    # @api private
    #: (Symbol key, untyped value, String context) -> void
    def self.check_chart_shape!(key, value, context)
      list = CHART_LISTS[key]
      return if value.nil? || (value.equal?(false) && !list.equal?(:only)) || (value.equal?(true) && key.equal?(:data_table))
      return if list && value.is_a?(Array) && value.all?(Hash)
      return if !list.equal?(:only) && value.is_a?(Hash)

      # What gives the series of a chart need not be an Array; {chart_series_list} checks it.
      return if key.equal?(:series) && !value.is_a?(Array)

      expected = { nil => "a Hash", only: "an Array of Hashes", or_one: "a Hash or an Array of Hashes" }.fetch(list)
      raise ArgumentError, "#{context}: takes #{expected}, got #{value.inspect}"
    end

    # Yields a part of a chart and each part inside it that is a Hash: its kind, a key of
    # CHART_PARTS, the Hash, and what leads to it for messages.
    #
    # @api private
    #: (Symbol kind, untyped value, String context) { (Symbol, Hash[Symbol, untyped], String) -> void } -> void
    def self.each_chart_part(kind, value, context, &)
      value.each { |item| each_chart_part(kind, item, context, &) } if value.is_a?(Array)
      return unless value.is_a?(Hash)

      yield kind, value, context
      parts = CHART_PARTS.fetch(kind).fetch(:parts)
      value.each { |key, item| each_chart_part(parts.fetch(key), item, "#{context} #{chart_part_name(key)}", &) if parts.key?(key) }
    end

    # A reference to cells with their sheet, as the data of a chart needs it.
    CHART_SHEET = %r{(?:'(?:[^']|'')+'|[^\s'!(),;:*?{}+\-=<>&^/"%]+)!}
    CHART_CELLS = /\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7}|[Rr]\d+[Cc]\d+(?::[Rr]\d+[Cc]\d+)?/
    # What Excel takes for the data of a series: ranges, a name with the sheet or the workbook in front
    # of it, or the values themselves.
    CHART_DATA = /\A\s*(?:\(?\s*#{CHART_SHEET}(?:#{CHART_CELLS})(?:\s*,\s*#{CHART_SHEET}(?:#{CHART_CELLS}))*\s*\)?|#{CHART_SHEET}[\p{L}_\\][\p{L}\p{N}_.\\?]*|\{.*\})\s*\z/m
    private_constant :CHART_SHEET, :CHART_CELLS, :CHART_DATA

    # Warns for the data of a series that does not name cells. Excel opens the chart without the series,
    # or without its categories, and says nothing.
    #
    # @param chart [Hash{Symbol => Object}] A chart as {chart_of_sheet} returns it.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] chart) -> void
    def self.warn_chart_references(chart)
      chart[:series]&.each do |item|
        CHART_REFERENCES.each do |key|
          cells = item[key]
          next if cells.nil? || cells.to_s.match?(CHART_DATA)

          warn_unwritten_value("chart series #{chart_part_name(key)} #{cells.inspect} names no cells, and Excel leaves the data out; " \
                               "give a range, such as \"Sheet1!A1:A3\" or \"'My Sheet'!A1:A3\"")
        end
        [item[:error_bars], *item[:error_bars_list]].grep(Hash) { |bars| warn_error_bar_amounts(bars) }
      end
    end

    # Warns for error bars whose amounts Excel does not show.
    #
    # @api private
    #: (Hash[Symbol, untyped] bars) -> void
    def self.warn_error_bar_amounts(bars)
      custom = bars[:val_type].to_s.match?(/\Acust(?:om)?\z/)
      amounts = bars.slice(:plus, :minus).compact
      warn_unwritten_value("error_bars: of value_type: :custom has no amounts; give plus: or minus:") if custom && amounts.empty?
      amounts.each do |key, cells|
        warn_unwritten_value("error_bars #{key}: #{cells.inspect} is not used by value_type: #{bars[:val_type].inspect}; it takes value_type: :custom") unless custom
        warn_unwritten_value("error_bars #{key}: #{cells.inspect} names no cells; give a range, such as \"Sheet1!A1:A3\", or one amount as value:") unless cells.to_s.match?(CHART_DATA)
      end
    end

    # Returns the keywords of a chart with the overlap that puts the bars of a stacked chart on each
    # other, unless the caller gives one. Excel draws them next to each other without it, and writes it
    # for each stacked chart that is made in Excel.
    #
    # @param chart [Hash{Symbol => Object}] A chart as {held_chart_keywords} returns it.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (Hash[Symbol, untyped] chart) -> Hash[Symbol, untyped]
    def self.stacked_chart(chart)
      return chart unless chart[:overlap].nil?

      series = chart[:series] || []
      stacked = (series.empty? ? [{}] : series).zip(chart_series_types(chart)).any? do |item, type|
        %i[bar column].include?(type) && %i[stacked percent_stacked].include?(item[:grouping] || chart[:grouping])
      end
      stacked ? chart.merge(overlap: 100) : chart
    end

    # Returns the overlap that a new grouping gives a chart: the one of {stacked_chart} for bars that
    # are stacked, and none in the place of that one for bars that no longer are.
    #
    # @param changes [Hash{Symbol => Object}] The keywords given to with.
    # @param held [Hash{Symbol => Object}] What the chart holds.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (Hash[Symbol, untyped] changes, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
    def self.regrouped_chart(changes, held)
      return {} if changes[:grouping].nil? || changes.key?(:overlap)

      before, after = [held, { **held, **changes }].map { |chart| stacked_chart({ **chart, overlap: nil })[:overlap] }
      return {} if before == after || ![nil, 100].include?(held[:overlap])

      { overlap: after }
    end

    # Warns for each number and flag of a chart that is given as a value of another type, and for
    # a part that takes a Hash and is given as something that is not written.
    #
    # @param chart [Hash{Symbol => Object}] A chart as {held_chart_keywords} returns it.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] chart) -> void
    def self.warn_chart_values(chart)
      each_chart_part(:chart, chart, "chart") do |kind, part, context|
        part.each do |key, value|
          form = chart_value_form(kind, key, value)
          warn_value("#{context} #{chart_value_name(key)}", form, value) if form
        end
      end
    end

    # Warns for each keyword of a chart that its type, or another keyword, leaves nothing to write
    # for: the axes of a pie chart, a series axis without a surface, a value axis that no series
    # is drawn on, units of days without a date axis, the labels of categories on the axis of a scatter chart, which has numbers. What Excel ignores in a file is written, and not a part of this.
    #
    # @param chart [Hash{Symbol => Object}] A chart as {held_chart_keywords} returns it.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] chart) -> void
    def self.warn_unused_chart_keywords(chart)
      series = chart[:series] || []
      types = chart_series_types(chart)
      warn_clustered_lines(chart, types)
      CHART_TYPE_KEYWORDS.each do |key, uses|
        warn_unwritten_keyword(chart_part_name(key), nil, "chart with series of type #{types.uniq.map(&:inspect).join(", ")}") unless chart[key].nil? || types.intersect?(uses)
      end
      series.zip(types) do |item, type|
        unused = CHART_SERIES_TYPE_KEYWORDS.filter_map { |key, uses| (key[/\A(?:marker(?=_)|error_bars)/] || chart_part_name(key)).to_sym if item[key] && !uses.include?(type) }
        unused.uniq.each { |key| warn_unwritten_keyword(key, nil, "chart series of type #{type.inspect}") }
      end
      with_axes = (series.empty? ? [{}] : series).zip(types).reject { |_, type| CHART_SLICES.include?(type) }.map(&:first)
      warn_unused_value_axis(chart, with_axes) unless with_axes.empty?
      each_chart_part(:chart, chart, "chart") do |kind, part, context|
        warn_unwritten_keyword(:crosses_at, nil, "#{context} with crosses:") if part[:crosses] && part[:crosses_at]
        warn_unwritten_value("#{context} has no built_in_unit: and no custom_unit:, and is not written to the file") if kind.equal?(:display_units) && !part[:built_in_unit] && !part[:cust_unit]
        next if !kind.equal?(:category_axis) || part[:type].equal?(:date)

        xy = chart_of_points?(chart)
        (xy ? CHART_DATE_KEYWORDS - CHART_UNIT_KEYWORDS : CHART_DATE_KEYWORDS).each { |key| warn_unwritten_keyword(key, nil, "#{context} without type: :date") if part[key] }
        next unless xy

        CHART_CATEGORY_KEYWORDS.each { |key| warn_unwritten_keyword(chart_part_name(key), nil, "#{context} with series of type #{types.uniq.map(&:inspect).join(", ")}") unless part[key].nil? }
      end
    end

    # Warns for the grouping of columns that is given to a chart or a series of another type. Excel
    # opens no file with it.
    #
    # @api private
    #: (Hash[Symbol, untyped] chart, Array[untyped] types) -> void
    def self.warn_clustered_lines(chart, types)
      others = types.reject { |type| CLUSTERED_TYPES.include?(type) }
      given = chart[:grouping] == :clustered && others.size == types.size ? { "chart" => others[0] } : {}
      (chart[:series] || []).zip(types) { |item, type| given["chart series"] ||= type if item[:grouping] == :clustered && others.include?(type) }
      given.each { |what, type| warn_unwritten_value("#{what} grouping: :clustered is not written for type #{type.inspect}; it is that of bars and columns") }
    end

    # Returns +chart+ and +series+ without the options that the file has no place for in series of
    # +type+. A chart of more than one type has each of its options where the type takes it.
    #
    # @api private
    #: (Symbol type, Hash[Symbol, untyped] chart, Hash[Symbol, untyped] series) -> [Hash[Symbol, untyped], Hash[Symbol, untyped]]
    def self.chart_options_of_type(type, chart, series)
      [
        chart.select { |key, _value| CHART_TYPE_KEYWORDS.fetch(key, [type]).include?(type) },
        series.select { |key, _value| CHART_SERIES_TYPE_KEYWORDS.fetch(key, [type]).include?(type) }
      ]
    end

    # Warns for the value axis of a chart that none of its series with axes, at least one, is drawn on.
    #
    # @api private
    #: (Hash[Symbol, untyped] chart, Array[Hash[Symbol, untyped]] series) -> void
    def self.warn_unused_value_axis(chart, series)
      warn_unwritten_keyword(:secondary_value_axis, nil, "chart without a series with secondary_axis: true") if chart[:secondary_value_axis] && series.none? { |item| item[:secondary_axis] }
      warn_unwritten_keyword(:value_axis, nil, "chart whose series all have secondary_axis: true") if chart[:value_axis] && series.all? { |item| item[:secondary_axis] }
    end

    # Returns what the keyword +key+ of a chart part takes when +value+ is not that, or nil.
    #
    # @api private
    #: (Symbol kind, untyped key, untyped value) -> String?
    def self.chart_value_form(kind, key, value)
      return if value.nil?

      type = CHART_VALUE_TYPES.fetch(kind, {})[key]
      return value_form(type, value) if type
      return ("an Array of Integers of at least 0" unless value.all? { |index| Elements::AttributeTypes.match?(0.., index) }) if key.equal?(:cust_split) && value

      spec = CHART_PARTS.fetch(kind)
      part = spec.fetch(:parts)[key]
      return if value.is_a?(Hash)
      return ("a String or a Hash" unless value.is_a?(String)) if key.equal?(:num_fmt)
      return ("a String, a Symbol, or a Hash" unless Elements::AttributeTypes.match?(:text, value)) if CHART_TITLES.include?(part) && value
      return "a Hash" if key.equal?(:fill) && spec.fetch(:fill) && [*spec.fetch(:old).keys, *spec.fetch(:hashes).keys].none?(:fill)
      return (":date" unless value.equal?(:date)) if kind.equal?(:category_axis) && key.equal?(:type)
      return (":num, or nil for texts" unless %i[num str].include?(value)) if key.equal?(:cat_ref_type) && value
      return ("true, false, or a Hash" unless Elements::AttributeTypes.match?(:boolean, value)) if CHART_SWITCHES.include?(part) || key.equal?(:secondary_value_axis)

      "a Hash" if CHART_SETTINGS.include?(part)
    end

    # Returns the description of +type+, one of {Elements::AttributeTypes}, when +value+ does not
    # match it, or nil.
    #
    # @api private
    #: (untyped type, untyped value) -> String?
    def self.value_form(type, value)
      Elements::AttributeTypes.describe(type) unless value.nil? || Elements::AttributeTypes.match?(type, value)
    end

    # Warns for a flag of a whole file that is neither true nor false. nil warns too: it turns off
    # what the default turns on.
    #
    # @api private
    #: (String name, untyped value) -> void
    def self.warn_flag(name, value)
      warn_value(name, "true or false", value) unless true.equal?(value) || false.equal?(value)
    end

    # Returns the type that a series of a chart is written as: its own, or the one of the chart. A
    # column chart is a bar chart with a direction, in 3-D too.
    #
    # @api private
    #: (Hash[Symbol, untyped] series, untyped chart_type) -> untyped
    def self.chart_series_type(series, chart_type)
      combo = chart_type.equal?(:combo)
      type = series[:type] || (series[:chart_type] if combo) || (chart_type unless combo) || :bar
      COLUMN_TYPES.key(type) || type
    end

    # Returns the type of each series of a chart, or of the one series that a chart without any stands for.
    #
    # @api private
    #: (Hash[Symbol, untyped] chart) -> Array[untyped]
    def self.chart_series_types(chart)
      series = chart[:series] || []
      (series.empty? ? [{}] : series).map { |item| chart_series_type(item, chart[:type]) }
    end

    # Whether every series of a chart is of points with two numbers, so that the horizontal axis is
    # a value axis.
    #
    # @api private
    #: (Hash[Symbol, untyped] chart) -> bool
    def self.chart_of_points?(chart)
      chart_series_types(chart).all? { |type| CHART_XY_TYPES.include?(type) }
    end

    # Warns that +what+ takes +form+ and was given +value+, which is written as it is or not at all.
    #
    # @api private
    #: (String what, String form, untyped value) -> nil
    def self.warn_value(what, form, value)
      Deprecation.warn("#{what}: takes #{form}, got #{value.inspect}. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
    end

    # Raises because +what+ takes +form+ and was given +value+, which cannot be written.
    #
    # @raise [ArgumentError]
    # @api private
    #: (String what, String form, untyped value) -> bot
    def self.reject_value(what, form, value)
      raise ArgumentError, "#{what}: takes #{form}, got #{value.inspect}"
    end

    # Returns the number that a setter of a builder is given. A value of another kind that has a
    # number is taken with a warning, as the setters of 0.3 did.
    #
    # @raise [ArgumentError] If the value has no number.
    # @api private
    #: (String setter, untyped value) -> Integer?
    def self.integer_option(setter, value)
      return value if value.nil? || value.is_a?(Integer)

      reject_value(setter, "an Integer", value) unless value.respond_to?(:to_i)
      warn_value(setter, "an Integer", value)
      value.to_i
    end

    # Returns the flag that a setter of a builder is given, for a flag that is not false when it is
    # not given. The setters of 0.3 take nil for false, where the keywords take it for no value.
    #
    # @api private
    #: (String setter, untyped value) -> untyped
    def self.flag_option(setter, value)
      return value unless value.nil?

      Deprecation.warn("#{setter} takes nil for false, and will take it for no value in version 0.4.0. Pass false.", uplevel: nil)
      false
    end

    # Warns for each option of a chart that a block gives another value than the keyword that
    # +given+ holds. The one of the keyword is written.
    #
    # @api private
    #: (Hash[Symbol, untyped] given, Hash[Symbol, untyped] held) -> void
    def self.warn_chart_block(given, held)
      given.each do |key, value|
        next if held[key] == value

        Deprecation.warn("chart #{key}: is given as a keyword, and what the block gives for it is not written. The block will change what the keywords give in version 0.4.0, as the block of table does. Give it in one of them.", uplevel: nil)
      end
    end

    # Returns the name of a keyword of a chart part for messages: the one that 0.4.0 keeps, with
    # the keyword of the +marker:+ that a series or a data point holds as one of its own.
    #
    # @api private
    #: (untyped key) -> String
    def self.chart_value_name(key)
      chart_part_name(key).to_s.sub("marker_", "marker ")
    end

    # The types whose series stand beside each other.
    CLUSTERED_TYPES = %i[bar column bar3d column3d].freeze
    private_constant :CLUSTERED_TYPES

    # The keywords of a series that name the cells of its data.
    CHART_REFERENCES = %i[categories values bubble_size_ref cat_ref val_ref].freeze
    private_constant :CHART_REFERENCES

    # Returns a series of a chart as a chart holds it: +trendlines:+ given as one Hash becomes an
    # Array of it, and +error_bars:+ given as an Array is held as +error_bars_list+.
    #
    # @param series [Hash{Symbol => Object}] The keywords of a series.
    # @param context [String] What takes the series, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If the data is given as something else than the range of its cells, if
    #   the name is neither a String nor a Symbol, or if one of these forms, which 0.3.4 added, is given together with the keyword that 0.4.0 rejects. A pair in the forms taken before is written as it was, with the
    #   warning for the keyword that 0.4.0 rejects.
    # @api private
    #: (Hash[Symbol, untyped] series, String context) -> Hash[Symbol, untyped]
    def self.held_chart_series(series, context)
      trendlines = series[:trendlines]
      if trendlines.is_a?(Hash)
        raise ArgumentError, "#{context} takes :trendlines or :trendline, not both" if series[:trendline]

        series = series.merge(trendlines: [trendlines])
      end
      CHART_REFERENCES.each do |key|
        cells = series[key]
        raise ArgumentError, "#{context} #{chart_part_name(key)}: takes the range of the cells, such as \"Sheet1!$A$1:$A$3\", got #{cells.inspect}" if cells && !text?(cells)
      end

      name = series[:name]
      raise ArgumentError, "#{context} name: takes a String, such as \"Sheet1!$B$1\", got #{name.inspect}" if name && !text?(name)

      error_bars = series[:error_bars]
      return series unless error_bars.is_a?(Array)
      raise ArgumentError, "#{context} takes :error_bars or :error_bars_list, not both" if series[:error_bars_list]

      series.except(:error_bars).merge(error_bars_list: error_bars)
    end

    # Whether +value+ is a String or a Symbol.
    #
    # @api private
    #: (untyped value) -> bool
    def self.text?(value)
      case value
      when String, Symbol then true
      else false
      end
    end

    # Validates enum values in +opts+ against canonical Symbols in {Elements::Enums}.
    #
    # @param opts [Hash]
    # @param mapping [Hash{Symbol => Symbol}] Field-to-enum-category map.
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] opts, Hash[Symbol, Symbol] mapping) -> Hash[Symbol, untyped]
    def self.validate_enum_fields!(opts, mapping)
      mapping.each { |field, category| Elements::Enums.normalize_input!(category, opts[field], name: field) }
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
      underline = hash[:underline]
      Elements::Enums.normalize_input!(:underline, underline) unless [true, false].include?(underline)
      validate_enum_fields!(hash, FONT_FILL_STYLE_ENUMS)
    end

    # Warns for a text that is to be above and below the line, of which a font has one.
    #
    # @api private
    #: (Hash[Symbol, untyped] options) -> void
    def self.warn_two_scripts(options)
      warn_unwritten_value("superscript: and subscript: are given together, and a text has one of them") if options[:superscript] && options[:subscript]
    end

    # Returns the font options of a rich text run as the keywords of {Elements::Font}:
    # +superscript: true+ and +subscript: true+ set +vertical_align+ unless it is given.
    #
    # @param options [Hash] Font options given to Xlsxrb.rich_text.
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.run_font_options(options)
      return options unless options.key?(:superscript) || options.key?(:subscript)

      warn_two_scripts(options)
      font = options.except(:superscript, :subscript)
      font[:vertical_align] ||= :superscript if options[:superscript]
      font[:vertical_align] ||= :subscript if options[:subscript]
      font
    end

    DXF_FONT_KEYS = { font_color: :color, bold: :bold, italic: :italic, underline: :underline, font_size: :size, font_name: :name }.freeze
    private_constant :DXF_FONT_KEYS

    # The words that others have for the format of a rule.
    CONDITIONAL_FORMAT_HINTS = { format: "font: and fill:", style: "font: and fill:" }.freeze
    private_constant :CONDITIONAL_FORMAT_HINTS

    # The colors of a pattern fill, whose names change in 0.4.0 (ADR 0039), as {rename_keywords} takes them.
    #
    # @api private
    FILL_KEYWORDS = { renames: { foreground_color: :fg_color, background_color: :bg_color }.freeze }.freeze
    # The outline level of a named cell style, whose name changes in 0.4.0 (ADR 0039).
    #
    # @api private
    CELL_STYLE_KEYWORDS = { renames: { outline_level: :i_level }.freeze }.freeze
    # The application properties whose names change in 0.4.0 (ADR 0054).
    APP_PROPERTIES_KEYWORDS = { renames: { document_security: :doc_security, shared_document: :shared_doc }.freeze }.freeze
    private_constant :APP_PROPERTIES_KEYWORDS
    # The keywords of a conditional format whose names change in 0.4.0 (ADR 0039), and the keywords that
    # 0.4.0 rejects because another keyword takes the same value: the formulas, and the color, colors,
    # and icons that belong to the data bar, color scale, and icon set. {warn_dxf_of_font_and_fill}
    # warns for dxf:.
    #
    # @api private
    CONDITIONAL_FORMAT_KEYWORDS = {
      renames: { standard_deviation: :std_dev, differential_format_id: :dxf_id }.freeze,
      deprecated: {
        format_id: :differential_format_id, formula: :formulas, color: "data_bar: { color: }",
        colors: "color_scale: { colors: }", icon_style: "icon_set: { icon_style: }"
      }.freeze
    }.freeze
    # The thresholds of a color scale, a data bar, and an icon set, whose name changes in 0.4.0 (ADR 0054).
    #
    # @api private
    VISUAL_RULE_KEYWORDS = { renames: { thresholds: :cfvo }.freeze }.freeze
    # The keywords of a threshold whose names change in 0.4.0 (ADR 0054).
    #
    # @api private
    THRESHOLD_KEYWORDS = { renames: { value: :val, greater_than_or_equal: :gte }.freeze }.freeze
    # Those of an icon set, with the name of its icons, which 0.4.0 takes as icon_style: only.
    ICON_SET_KEYWORDS = { **VISUAL_RULE_KEYWORDS, deprecated: { icon_set: :icon_style }.freeze }.freeze
    private_constant :ICON_SET_KEYWORDS
    # The index of the differential format of a sort condition, whose name changes in 0.4.0 (ADR 0041).
    SORT_CONDITION_KEYWORDS = { renames: { differential_format_id: :dxf_id }.freeze }.freeze
    # The indexes of the differential formats of a table column, whose names change in 0.4.0 (ADR 0041).
    #
    # @api private
    TABLE_COLUMN_KEYWORDS = {
      renames: {
        header_row_differential_format_id: :header_row_dxf_id, data_differential_format_id: :data_dxf_id,
        totals_row_differential_format_id: :totals_row_dxf_id
      }.freeze,
      # A stream writes data_formula as the formula of a calculated column, and a built workbook rejects it.
      deprecated: { data_formula: :calculated_column_formula }.freeze
    }.freeze
    # The number format id of a pivot data field, whose name changes in 0.4.0 (ADR 0041).
    PIVOT_DATA_FIELD_KEYWORDS = { renames: { number_format_id: :num_fmt_id }.freeze }.freeze
    private_constant :SORT_CONDITION_KEYWORDS, :PIVOT_DATA_FIELD_KEYWORDS
    # The keywords of the format of a conditional format whose names change in 0.4.0, and the ones that
    # 0.4.0 rejects because a style and the value objects take only the other name.
    conditional_format_parts = {
      font: { deprecated: { sz: :size, vert_align: :vertical_align }.freeze }.freeze,
      fill: { **FILL_KEYWORDS, deprecated: { pattern: :pattern_type, color: :foreground_color, fill_color: :foreground_color }.freeze }.freeze
    }.freeze
    CONDITIONAL_FORMAT_PART_KEYWORDS = {
      nested: { **conditional_format_parts, dxf: { deprecated: { num_fmt: :number_format }.freeze, nested: conditional_format_parts }.freeze }.freeze
    }.freeze
    private_constant :CONDITIONAL_FORMAT_PART_KEYWORDS

    # What each group of style options takes, as an error message shows it.
    OPTION_GROUP_FORMS = {
      font: '{ name: "Arial", size: 12 }, or font_name: "Arial"',
      fill: '{ pattern_type: :solid, foreground_color: "FFFF00" }, or fill_color: "FFFF00"',
      fill_gradient: '{ type: :linear, stops: [{ position: 0, color: "FFFFFF" }, { position: 1, color: "FFFF00" }] }',
      border: "{ top: :thin }, or border_all: :thin",
      alignment: "{ horizontal: :center }, or align_horizontal: :center",
      protection: "{ locked: false }, or locked: false",
      dxf: "{ border: { top: { style: :thin } } }"
    }.freeze
    private_constant :OPTION_GROUP_FORMS

    # Returns +value+, a group of style options, when it is a Hash, or nil for nil and false. A group
    # that was read, such as an {Elements::Font}, converts to a Hash.
    #
    # @api private
    # @raise [ArgumentError] If it is a value of another kind.
    #: (Symbol group, untyped value) -> untyped
    def self.option_group!(group, value)
      return value if value.respond_to?(:to_hash)
      return if [nil, false].include?(value)

      raise ArgumentError, "Invalid #{group}: #{value.inspect} (expected a Hash such as #{OPTION_GROUP_FORMS.fetch(group)})"
    end

    # Returns a font, a fill, or a differential format given as a Hash with Symbol keys, those of its
    # own parts included, and another value as it is.
    #
    # @api private
    #: (untyped part) -> untyped
    def self.symbol_format_keys(part)
      case part
      when Hash then symbol_keys(part).transform_values { |value| symbol_format_keys(value) }
      else part
      end
    end

    # Returns the priorities of the rules of a sheet from those that are given: a rule without one has
    # its position, or the next number that no other rule has.
    #
    # @api private
    #: (Array[Integer?] given) -> Array[Integer]
    def self.rule_priorities(given)
      taken = given.compact.to_h { |priority| [priority, true] }
      last = 0
      given.each_with_index.map do |priority, index|
        next priority if priority

        last = [last, index].max + 1
        last += 1 while taken.key?(last)
        last
      end
    end

    # Returns the options of a rule with the font and the fill of its keywords put into dxf:, which a
    # rule has one of. A number of a format of the workbook takes none of them.
    #
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.with_one_format(opts)
      return opts unless opts[:dxf] || opts[:dxf_id]

      opts = opts.dup
      flat = extract_dxf_from_rule!(opts)
      if opts[:dxf_id]
        given = [*flat&.keys, *(:dxf if opts[:dxf])]
        warn_unwritten_value("#{given.map { |part| "#{part}:" }.join(" and ")} of a conditional format is not written next to differential_format_id:, which is the whole format") if given.any?
        return opts.except(:dxf)
      end
      return opts if flat.nil?

      held = dxf_keywords(opts[:dxf].to_h.compact)
      dxf_keywords(flat).each do |part, value|
        value = value.compact
        before = normalize_colors(held[part].to_h.compact, %i[color fg_color bg_color])
        value = { **before, **value } if part == :font
        lost = before.any? { |key, old| value[key] != old }
        warn_unwritten_value("#{part}: of a conditional format replaces that of dxf:; give one of them") if lost
        held[part] = value
      end
      opts.merge(dxf: held)
    end

    # Returns what is wrong with the format of a conditional format, such as an option that a font
    # does not have, or nil.
    #
    # @param rule [Hash] A rule that {normalize_conditional_format} returned; it is not changed.
    # @return [String, nil]
    # @raise [ArgumentError] If a color of +font:+ or +fill:+ is no color, or the number format is no Hash.
    # @api private
    #: (Hash[Symbol, untyped] rule) -> String?
    def self.rule_format_problem(rule)
      flat = extract_dxf_from_rule!(rule.dup)
      return if rule[:dxf_id]

      dxf = rule[:dxf] || flat
      return unless dxf.is_a?(Hash)

      case number_format = dxf.values_at(:number_format, :num_fmt).find(&:itself)
      when nil, Hash, Elements::NumberFormat then nil
      else reject_value("conditional_format dxf number_format", "a Hash of number_format_id: and format_code:", number_format)
      end
      begin
        Elements::DifferentialFormat.new(**dxf_keywords(dxf))
        nil
      rescue ArgumentError => e
        e.message
      end
    end

    # Extracts a differential format (dxf) hash from a conditional formatting rule hash.
    # Mutates the rule hash by deleting extracted font and fill keys.
    #
    # @param rule [Hash]
    # @return [Hash, nil]
    #: (Hash[Symbol, untyped] rule) -> Hash[Symbol, untyped]?
    def self.extract_dxf_from_rule!(rule)
      font = { **rule.delete(:font).to_h, **rule.slice(*DXF_FONT_KEYS.keys).transform_keys(DXF_FONT_KEYS) }
      fill = rule.delete(:fill).to_h.dup
      rule.slice(:fill_color).each_value { |color| fill.update(pattern: :solid, fg_color: color) }
      rule.delete_if { |key, _| key == :fill_color || DXF_FONT_KEYS.key?(key) }

      dxf = { font: font, fill: fill }.reject { |_, part| part.empty? }
      dxf.transform_values! { |part| validate_font_fill_enums!(normalize_colors(part, %i[color fg_color bg_color])) }
      differential_fill(dxf) unless dxf.empty?
    end

    # Returns a differential format whose solid fill has its color as the background color too.
    # Excel shows a solid fill in the foreground color in a cell, and in the background color in
    # a differential format, where a foreground color alone shows as white.
    #
    # @param dxf [Hash, Elements::DifferentialFormat] The format; it is not changed.
    # @return [Hash, Elements::DifferentialFormat]
    # @api private
    #: (untyped dxf) -> untyped
    def self.differential_fill(dxf)
      fill = dxf.to_h[:fill].to_h
      if fill[:gradient]
        fill = gradient_only(fill)
      else
        solid = [nil, :solid].include?(fill[:pattern] || fill[:pattern_type])
        color = fill.values_at(:fg_color, :color, :fill_color).find(&:itself)
        return dxf if fill[:bg_color] || !color || !solid

        fill = { **fill.except(:pattern), pattern_type: :solid, bg_color: color }
      end
      case dxf
      when Hash then dxf.merge(fill: fill)
      else dxf.with(fill: Elements::Fill.new(**fill))
      end
    end

    # Returns the options of a fill with a gradient, which is all that such a fill writes.
    #
    # @raise [ArgumentError] If {Elements::Fill} does not take the gradient.
    #: (Hash[Symbol, untyped] fill) -> Hash[Symbol, untyped]
    def self.gradient_only(fill)
      fill.except(:gradient).compact.each_key { |key| warn_unwritten_keyword(key, nil, "a conditional_format fill with a gradient") }
      gradient = Elements::Fill.new(gradient: fill[:gradient]).gradient
      Elements::Enums.normalize_input!(:gradient_type, gradient.type, name: :type)
      { gradient: gradient }
    end
    private_class_method :gradient_only

    # Returns a differential format given to conditional_format as the keywords of
    # {Elements::DifferentialFormat}, with the keys that the writer of a stream also reads: +num_fmt+ for
    # +number_format+; +sz+ for +size+, +vert_align+ for +vertical_align+, and +superscript: true+
    # or +subscript: true+ for +vertical_align+ in the font; +color+ or +fill_color+ for
    # +fg_color+ in the fill. The name of the keyword wins over the other keys.
    #
    # @param dxf [Hash] The font, fill, and other parts of the format.
    # @return [Hash]
    # @api private
    #: (Hash[Symbol, untyped] dxf) -> Hash[Symbol, untyped]
    def self.dxf_keywords(dxf)
      dxf = fold_keys(dxf, :number_format, :num_fmt)
      case font = dxf[:font]
      when Hash then dxf[:font] = run_font_options(fold_keys(fold_keys(font, :size, :sz), :vertical_align, :vert_align))
      end
      case fill = dxf[:fill]
      when Hash then dxf[:fill] = fold_keys(fill, :fg_color, :color, :fill_color)
      end
      dxf
    end

    # Returns a copy of +hash+ without +aliases+, holding under +name+ the first value that is
    # set among +name+ and +aliases+.
    #
    # @api private
    #: (Hash[Symbol, untyped] hash, Symbol name, *Symbol aliases) -> Hash[Symbol, untyped]
    def self.fold_keys(hash, name, *aliases)
      value = hash.values_at(name, *aliases).find(&:itself)
      hash = hash.except(*aliases)
      hash[name] = value if value
      hash
    end

    # Returns a copy of +opts+ with the colors under +keys+ converted to {Elements::Color}.
    #
    # @api private
    #: (Hash[Symbol, untyped] opts, Array[Symbol] keys) -> Hash[Symbol, untyped]
    def self.normalize_colors(opts, keys)
      opts.to_h { |key, value| [key, keys.include?(key) ? Elements::Color.normalize(value) : value] }
    end

    # Returns a part of a conditional format with the colors that are given by name as those that they stand
    # for. The format is made after the call, and a name whose color changes warns in the call.
    #
    # @api private
    #: (untyped part, ?(String | Symbol)? key) -> untyped
    def self.named_colors(part, key = nil)
      case part
      when Hash then part.to_h { |name, value| [name, named_colors(value, name)] }
      when Symbol then (StyleBuilder.named_color_rgb(part) if key&.end_with?("color")) || part
      else part
      end
    end

    # Normalizes conditional format arguments (sqref, coordinate targeting, types, operators, color scales, icon sets).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [ConditionalFormatBuilder]
    # @return [Array<Hash>]
    #: (?(String | Symbol)? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_conditional_format(sqref = nil, **opts)
      if block_given?
        builder = ConditionalFormatBuilder.new(chosen_sqref(sqref, opts, "conditional format"), **opts)
        yield builder
        opts = builder.to_h
        sqref = nil
      else
        opts = validate_allowed_keywords(opts, allowed: CONDITIONAL_FORMAT_KEYS, context: "conditional_format", aliases: CONDITIONAL_FORMAT_HINTS, changes: CONDITIONAL_FORMAT_KEYWORDS)
      end
      opts = opts.merge(named_colors(opts.slice(:fill_color, :font_color, :font, :fill, :dxf)))
      # A format is made for each of them that is held.
      opts = opts.reject { |key, value| (value.nil? && (key == :fill_color || DXF_FONT_KEYS.key?(key))) || (value == false && %i[font fill].include?(key)) }
      sqrefs = target_sqrefs(sqref, opts, "conditional format")
      { font: opts[:font], fill: opts[:fill], dxf: opts[:dxf] || nil }.each { |group, value| option_group!(group, value) }
      opts = opts.merge(opts.slice(:font, :fill, :dxf).transform_values { |part| symbol_format_keys(part) })
      conditional_format_dxf(opts.slice(:font))
      opts[:dxf] = conditional_format_dxf(opts.fetch(:dxf)) if opts[:dxf]
      warn_dxf_of_font_and_fill(opts[:dxf])
      opts = rename_keywords(opts.except(*TARGET_KEYS), CONDITIONAL_FORMAT_PART_KEYWORDS, "conditional_format")

      check_option_types(:conditional_format, opts)
      opts[:text] = own_text(opts[:text].to_s) if opts[:text]
      type = opts[:type] || infer_conditional_format_type(opts)
      opts[:type] = type if type
      validate_enum_fields!(opts, CONDITIONAL_FORMAT_ENUMS)
      dxf_parts = case dxf = opts[:dxf] when Hash then dxf.values_at(:font, :fill) end
      [opts, opts[:font], opts[:fill], *dxf_parts].each { |part| case part when Hash then validate_font_fill_enums!(part) end }
      opts[:dxf] = differential_fill(opts[:dxf]) if opts[:dxf]
      opts[:fill] = gradient_only(opts[:fill].to_h) if opts[:fill].to_h[:gradient]

      formula = opts.delete(:formula)
      formulas = opts.delete(:formulas) { formula }
      # Array() takes a Time apart.
      formulas = [formulas] if date?(formulas)
      Array(formulas).each do |text|
        warn_date_text(text, "formulas: of a conditional format")
        warn_unwritten_value("formulas: of a conditional format has #{text}, which is no number of a sheet") if text.is_a?(Float) && !text.finite?
      end
      opts[:formulas] = Array(formulas).map { |text| formula_string(text) } unless formulas.nil?
      format_id = opts.delete(:format_id)
      opts[:dxf_id] ||= format_id if format_id

      misplaced = misplaced_rule_keys(type, opts)
      misplaced.each { |key| warn_unwritten_keyword(key, nil, "a conditional_format of type #{type.inspect}") }
      opts = opts.except(*misplaced)
      colors = opts.delete(:colors)
      icon_style = opts.delete(:icon_style)
      visual = {
        color_scale: (normalize_color_scale(opts[:color_scale], colors) if opts.key?(:color_scale) || type == :color_scale),
        data_bar: normalize_data_bar(opts[:data_bar]),
        icon_set: (normalize_icon_set(opts[:icon_set], icon_style) if opts.key?(:icon_set) || type == :icon_set)
      }
      opts.update(visual.reject { |_, value| [nil, {}].include?(value) })

      opts = with_one_format(opts)
      rules = sqrefs.map { |ref| { **opts, **rule_formula(opts, ref), sqref: ref } }
      warn_incomplete_rule("conditional format on #{sqrefs[0]}", missing_in_conditional_format(rules[0]))
      rules
    end

    # The types of the rules that draw a scale, a bar, or icons, each under the key of its Hash.
    VISUAL_RULE_TYPES = %i[color_scale data_bar icon_set].freeze
    private_constant :VISUAL_RULE_TYPES

    # Returns the keys of the options given that a rule of +type+ is written without.
    #
    # @api private
    #: (untyped type, Hash[Symbol, untyped] opts) -> Array[Symbol]
    def self.misplaced_rule_keys(type, opts)
      return [] unless type

      keys = (VISUAL_RULE_TYPES - [type]).select { |key| opts[key] }
      keys << :formulas if VISUAL_RULE_TYPES.include?(type) && opts.fetch(:formulas, nil)&.any?
      keys << :above_average if type != :above_average && opts[:above_average] == false
      keys
    end

    # Warns about a conditional format or a data validation that lacks what it needs to work. Excel
    # opens a file with it, and the rule matches no cell, or every cell.
    #
    # @api private
    #: (String rule, String? problem) -> void
    def self.warn_incomplete_rule(rule, problem)
      warn_unwritten_value("The #{rule} #{problem}") if problem
    end

    # Returns what a conditional format lacks, or nil.
    #
    # @api private
    #: (Hash[Symbol, untyped] rule) -> String?
    def self.missing_in_conditional_format(rule)
      count = [*rule[:formulas]].size
      case type = rule[:type]
      when :cell_is
        operator = rule[:operator]
        needed = RANGE_OPERATORS.include?(operator) ? 2 : 1
        "has the operator #{operator.inspect}, which needs #{needed} in formulas:, and has #{count}" if operator && count < needed
      when :top10 then "is of type :top10 and has no rank: of 1 or more" if [nil, 0].include?(rule[:rank])
      when :color_scale, :data_bar, :icon_set then mismatched_cfvo(type, rule[type] || {})
      when :expression then "is of type :expression and has no formulas:" if count.zero?
      when :time_period then "is of type :time_period and has no time_period:" if count.zero? && !rule[:time_period]
      when *TEXT_RULE_OPERATORS.keys then "is of type #{type.inspect} and has no text: of 1 to #{MAX_FORMULA_TEXT} characters" if count.zero?
      end
    end

    # Returns what is wrong with the number of the thresholds of a color scale, a data bar, or an icon set, or nil.
    #
    # @api private
    #: (Symbol type, Hash[Symbol, untyped] part) -> String?
    def self.mismatched_cfvo(type, part)
      cfvo = part[:cfvo] or return
      case type
      when :color_scale
        colors = [*part[:colors]].size
        "gives #{colors} in colors: and #{cfvo.size} in thresholds: of color_scale:, which takes 2 or 3 of both" unless colors == cfvo.size && colors.between?(2, 3)
      when :data_bar
        "gives #{cfvo.size} in thresholds: of data_bar:, which takes 2" unless cfvo.size == 2
      else
        icons = (Elements::Enums.to_xml(:cf_icon_set, part[:icon_set]) || "3").to_i
        "gives #{cfvo.size} in thresholds: of icon_set:, which takes one for each of its #{icons} icons" unless cfvo.size == icons
      end
    end

    # The formulas that Excel evaluates for the rules on texts, blanks, and errors. It writes them next
    # to the type, and a rule without one matches no cell.
    RULE_FORMULAS = {
      contains_text: "NOT(ISERROR(SEARCH(%<text>s,%<cell>s)))",
      not_contains_text: "ISERROR(SEARCH(%<text>s,%<cell>s))",
      begins_with: "LEFT(%<cell>s,LEN(%<text>s))=%<text>s",
      ends_with: "RIGHT(%<cell>s,LEN(%<text>s))=%<text>s",
      contains_blanks: "LEN(TRIM(%<cell>s))=0",
      not_contains_blanks: "LEN(TRIM(%<cell>s))>0",
      contains_errors: "ISERROR(%<cell>s)",
      not_contains_errors: "NOT(ISERROR(%<cell>s))"
    }.freeze
    # The operators that go with the rules on a text.
    TEXT_RULE_OPERATORS = { contains_text: :contains_text, not_contains_text: :not_contains, begins_with: :begins_with, ends_with: :ends_with }.freeze
    # The operators that compare with two values.
    RANGE_OPERATORS = %i[between not_between].freeze
    # The longest text that a formula of Excel holds.
    MAX_FORMULA_TEXT = 255
    private_constant :RULE_FORMULAS, :TEXT_RULE_OPERATORS, :RANGE_OPERATORS, :MAX_FORMULA_TEXT

    # Returns the formula, and the operator of a rule on a text, that a conditional format needs and
    # does not give. There is none for a text that is empty or longer than a formula holds.
    #
    # @param rule [Hash] The rule.
    # @param sqref [String] The ranges of the rule.
    # @return [Hash, nil]
    # @api private
    #: (Hash[Symbol, untyped] rule, String sqref) -> Hash[Symbol, untyped]?
    def self.rule_formula(rule, sqref)
      type = rule[:type]
      template = RULE_FORMULAS[type]
      return if template.nil? || [*rule[:formulas]].any?

      operator = TEXT_RULE_OPERATORS[type]
      text = Ooxml::Utils.utf8_text(rule[:text].to_s)
      return if operator && !Ooxml::Utils.utf16_length(text).between?(1, MAX_FORMULA_TEXT)

      # The formula is that of the first row and the first column of all ranges, whether or not
      # their cell is in one of them.
      rows, columns = sqref.split.flat_map { |ref| range_corners(ref) }.transpose
      cell = "#{Elements::Cell._column_letter(columns.min)}#{rows.min + 1}"
      formula = format(template, cell: cell, text: "\"#{text.gsub('"', '""')}\"")
      { operator: operator, **rule.compact.slice(:operator), formulas: [formula] }.compact
    end

    # Returns the format that +dxf:+ gives a conditional format, with its border as a style holds the
    # same border, so that a side can be given by its line alone, as in <tt>{ top: :thin }</tt>. Warns about a
    # value that a style does not take.
    #
    # @api private
    # @raise [ArgumentError] If a part of the format, or a side of its border, is not a Hash or what it is read as.
    #: (untyped dxf) -> untyped
    def self.conditional_format_dxf(dxf)
      return dxf unless dxf.is_a?(Hash)

      dxf.to_h do |group, part|
        # Excel takes a number from 164 on for a code of its own, and lets several formats have one number.
        next [group, dxf_number_format(part)] if %i[number_format num_fmt].include?(group) && part.is_a?(Hash)
        next [group, part] unless STYLE_GROUPS.include?(group)

        held = option_group!(group, part || nil)
        [group, held.is_a?(Hash) ? conditional_format_style(group, held) : held]
      end
    end

    # Returns the number and the code of a format, of which a caller can leave out one.
    #
    # @api private
    #: (Hash[Symbol, untyped] format) -> Hash[Symbol, untyped]
    def self.dxf_number_format(format)
      format = format.compact
      return { number_format_id: 164, **format } unless (key = %i[number_format_id num_fmt_id].find { |name| format.key?(name) })
      return format if format[:format_code]

      code = Ooxml::Utils::BUILTIN_NUM_FMT_CODES[format[key]]
      warn_unwritten_value("number_format of a conditional format has no format_code:, and #{format[key].inspect} is not the number of a built-in format") unless code
      code ? { **format, format_code: code } : format
    end

    STYLE_GROUPS = %i[font fill border alignment protection].freeze
    private_constant :STYLE_GROUPS

    # Returns the options of a group of a differential format, a border as a style holds it.
    #
    # @api private
    # @raise [ArgumentError] If a side of a border is of a kind that is not written.
    #: (Symbol group, Hash[Symbol, untyped] options) -> untyped
    def self.conditional_format_style(group, options)
      problem = rule_format_problem({ dxf: { group => options } })
      # A line of a border is also given by its number, which only the options of a style are read with.
      problem ||= "a numbered line" if group == :border && options.values.any? { |side| side.is_a?(Hash) && side[:style].is_a?(Integer) }
      taken = StyleBuilder::NESTED_OPTION_KEYS.fetch(group)
      return StyleBuilder.new.tap { |style| style.border = options }.border if problem && group == :border && (options.keys - taken).empty?

      # A problem is reported with those of the other parts. A format takes keys of a font, such as family:, that a style does not take.
      warn_untaken_style(group, options.slice(*taken)) unless problem || group == :fill
      # A text that is turned down is given as in a style, by a number below 0, and written by one above 90.
      degrees = options[:text_rotation] if group == :alignment
      degrees.is_a?(Numeric) && degrees.negative? ? options.merge(text_rotation: 90 - degrees) : options
    end

    # Warns about the first value of a group of style options that a style does not take.
    #
    # @api private
    #: (Symbol group, Hash[Symbol, untyped] options) -> void
    def self.warn_untaken_style(group, options)
      StyleBuilder.new.public_send(:"#{group}=", options)
    rescue ArgumentError => e
      warn_unwritten_value("conditional_format #{group}: #{e.message}")
    end

    # Warns that dxf: of a conditional format is rejected from 0.4.0 where it holds a font, a fill,
    # or both, which font: and fill: take. A format with another part (a border, a number format,
    # an alignment, or a protection) has no other keyword, so it does not warn.
    #
    # @api private
    #: (untyped dxf) -> void
    def self.warn_dxf_of_font_and_fill(dxf)
      others = case dxf
               when Hash then dxf.compact.keys.map(&:to_s) - %w[font fill]
               when Elements::DifferentialFormat then [dxf.border, dxf.number_format, dxf.alignment, dxf.protection].compact
               else return
               end
      warn_deprecated_keyword(:dxf, ":font and :fill", "conditional_format") if others.empty?
    end

    # Returns the rule type that the given options imply, or nil.
    #
    # @api private
    #: (Hash[Symbol, untyped] opts) -> Symbol?
    def self.infer_conditional_format_type(opts)
      if opts[:time_period] then :time_period
      elsif opts[:rank] then :top10
      elsif !opts.values_at(:above_average, :equal_average, :std_dev).compact.empty? then :above_average
      elsif opts[:text] then TEXT_RULE_OPERATORS.key(opts[:operator]) || :contains_text
      elsif (visual = VISUAL_RULE_TYPES.find { |key| opts[key] }) then visual
      elsif opts[:formulas] || opts[:formula] then opts[:operator] ? :cell_is : :expression
      end
    end

    # Returns +value+, the color_scale:, data_bar:, or icon_set: of a conditional format, when it
    # is a Hash, or nil or false for none.
    #
    # @api private
    # @yieldreturn [String] The Hash to give, as the message shows it.
    # @raise [ArgumentError] If it is a value of another kind.
    #: (Symbol name, untyped value) { () -> String } -> untyped
    def self.conditional_format_part!(name, value)
      return value if !value || value.is_a?(Hash)

      raise ArgumentError, "Invalid #{name}: #{value.inspect} (expected a Hash such as #{yield})"
    end

    # Returns whether +part+ is a color scale, a data bar, or an icon set as a rule of a workbook holds
    # it: frozen with its thresholds, and with its colors as {Elements::Color} or its icons as
    # +icon_set:+. Given to a builder it has the names that 0.4.0 changes, which its caller did not
    # choose, so there is no warning for them.
    #
    # @api private
    #: (untyped part) -> bool
    def self.held_visual_rule?(part)
      return false unless part.is_a?(Hash) && part.frozen? && part[:cfvo].is_a?(Array)
      return false unless [part[:cfvo], *part[:cfvo]].all?(&:frozen?)

      drawn = [*part[:colors], part[:color]].compact
      drawn.empty? ? part.key?(:icon_set) : drawn.all?(Elements::Color)
    end

    # Returns the keywords of a color scale, a data bar, or an icon set under the names the 0.3 series
    # holds, and warns for the names that 0.4.0 rejects unless +warn+ is false.
    #
    # @api private
    #: (Hash[untyped, untyped] part, Array[Symbol] allowed, String context, Hash[Symbol, untyped] changes, bool warn) -> Hash[Symbol, untyped]
    def self.visual_rule_keywords(part, allowed, context, changes, warn)
      validate_allowed_keywords(rename_keywords(symbol_keys(part), changes, context, warn: warn), allowed: allowed, context: context, renamed: changes)
    end
    private_class_method :visual_rule_keywords

    # @api private
    #: (untyped scale, untyped colors, ?warn: bool) -> Hash[Symbol, untyped]
    def self.normalize_color_scale(scale, colors, warn: !held_visual_rule?(scale))
      scale = conditional_format_part!(:color_scale, scale) { '{ colors: ["F8696B", "63BE7B"] }' }
      scale = visual_rule_keywords(scale || {}, CF_COLOR_SCALE_KEYS, "color_scale", VISUAL_RULE_KEYWORDS, warn)
      colors = scale[:colors] || colors
      if colors
        reject_value("color_scale colors", "an Array of 2 or 3 colors", colors) unless colors.is_a?(Array)

        scale[:colors] = colors.map { |color| Elements::Color.normalize(color) }
        scale[:cfvo] ||= colors.size == 2 ? [{ type: :min }, { type: :max }] : [{ type: :min }, { type: :percent, value: "50" }, { type: :max }]
      end
      normalize_cfvo_option(scale, "color_scale", warn)
    end

    # @api private
    #: (untyped bar, ?warn: bool) -> untyped
    def self.normalize_data_bar(bar, warn: !held_visual_rule?(bar))
      # type: :data_bar alone gives the bar that a Hash without keys gives, so true is not a short form of it.
      bar = conditional_format_part!(:data_bar, bar) { '{ color: "5A8DD4" }, or type: :data_bar alone for the bar of the defaults' }
      case bar
      when Hash
        bar = visual_rule_keywords(bar, CF_DATA_BAR_KEYS, "data_bar", VISUAL_RULE_KEYWORDS, warn)
        normalize_cfvo_option(normalize_colors(bar, %i[color]), "data_bar", warn)
      else bar
      end
    end

    ICON_THRESHOLDS = { "4" => %w[0 25 50 75].freeze, "5" => %w[0 20 40 60 80].freeze }.freeze
    DEFAULT_ICON_THRESHOLDS = %w[0 33 67].freeze
    private_constant :ICON_THRESHOLDS, :DEFAULT_ICON_THRESHOLDS

    # Returns the icon style that +value+ is, has as its name in a file, or comes closest to,
    # and :three_arrows where it names none.
    #
    # @api private
    #: (untyped value) -> Symbol
    def self.icon_style_like(value)
      names = Elements::Enums.symbols_for(:cf_icon_set).map(&:to_s)
      text = value.to_s
      known = names.include?(text) || Elements::Enums.xml_values_for(:cf_icon_set).include?(text)
      style = known ? Elements::Enums.from_xml(:cf_icon_set, text) : closest_name(text, names)
      (style || :three_arrows).to_sym
    end

    # @api private
    #: (untyped icons, untyped style, ?warn: bool) -> Hash[Symbol, untyped]
    def self.normalize_icon_set(icons, style, warn: !held_visual_rule?(icons))
      # icon_set: is the Hash of the icon set, which names its icons as icon_style:.
      icons = conditional_format_part!(:icon_set, icons) { "{ icon_style: #{icon_style_like(icons).inspect} }" }
      icons = visual_rule_keywords(icons || {}, CF_ICON_SET_KEYS, "icon_set", ICON_SET_KEYWORDS, warn)
      style = icons[:icon_set] || style || icons[:icon_style]
      # The rule holds the name of its icons once, as a rule read from a file does.
      icons = icons.except(:icon_style)
      if style
        icons[:icon_set] = Elements::Enums.normalize_input!(:cf_icon_set, style, name: :icon_style)
        thresholds = ICON_THRESHOLDS.fetch(Elements::Enums.to_xml(:cf_icon_set, style)[0], DEFAULT_ICON_THRESHOLDS)
        icons[:cfvo] ||= thresholds.map { |value| { type: :percent, value: value } }
      end
      normalize_cfvo_option(icons, "icon_set", warn)
    end

    # @api private
    #: (Hash[Symbol, untyped] opts, String context, bool warn) -> Hash[Symbol, untyped]
    def self.normalize_cfvo_option(opts, context, warn)
      warn_criterion_values(opts, VISUAL_RULE_VALUES, context)
      cfvo = opts[:cfvo] or return opts
      reject_value("#{context} thresholds", "an Array of Hashes of type:, value:, greater_than_or_equal:", cfvo) unless cfvo.is_a?(Array) && cfvo.all?(Hash)

      opts.merge(cfvo: normalize_cfvo_list!(cfvo, "#{context} thresholds", warn: warn))
    end

    # The keys of a threshold, a conditional format value object (cfvo), with the types of their values, and
    # the types of the options of a color scale, a data bar, and an icon set.
    CFVO_VALUES = { type: :cfvo_type, value: :formula, greater_than_or_equal: :boolean }.freeze
    VISUAL_RULE_VALUES = {
      min_length: Elements::AttributeTypes::UNSIGNED_INT, max_length: Elements::AttributeTypes::UNSIGNED_INT, show_value: :boolean, reverse: :boolean, percent: :boolean
    }.freeze
    # The types of the thresholds that have no value of their own.
    CFVO_WITHOUT_VALUE = %i[min max].freeze
    private_constant :CFVO_VALUES, :VISUAL_RULE_VALUES, :CFVO_WITHOUT_VALUE

    # Validates and normalizes conditional format value object (CFVO) entries.
    #
    # @param cfvos [Array<Hash>]
    # @param context [String] What holds them, for messages.
    # @param warn [Boolean] Whether to warn for the names that 0.4.0 rejects.
    # @return [Array<Hash>]
    # @raise [ArgumentError] If a +type:+ is unknown, or a keyword is given under both of its names.
    # @api private
    #: (Array[Hash[untyped, untyped]] cfvos, String context, ?warn: bool) -> Array[Hash[Symbol, untyped]]
    def self.normalize_cfvo_list!(cfvos, context, warn: true)
      cfvos.map do |entry|
        cfvo = rename_keywords(symbol_keys(entry), THRESHOLD_KEYWORDS, context, warn: warn)
        type = Elements::Enums.normalize_input!(:cfvo_type, cfvo[:type], name: :type)
        cfvo.except(:type, :val, :gte).each_key { |key| warn_unwritten_keyword(key, nil, context) }
        warn_criterion_values(cfvo.transform_keys(THRESHOLD_KEYWORDS.fetch(:renames).invert), CFVO_VALUES, context)
        warn_unwritten_value("#{context} of type #{type.inspect} has no value:") if type && !CFVO_WITHOUT_VALUE.include?(type) && cfvo[:val].nil?
        { **cfvo.slice(:type, :val, :gte), type: type, val: (formula_string(cfvo[:val]) unless cfvo[:val].nil?) }.compact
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
      length = Ooxml::Utils.utf16_length(Ooxml::Utils.utf8_text(text))
      return if length <= MAX_CELL_TEXT_LENGTH

      raise ArgumentError, "Cell text length #{length} exceeds Excel limit of 32,767 characters, counted in UTF-16 code units as Excel does"
    end

    # Raises ArgumentError if +text+ has bytes that are no characters. It cannot be written, and a
    # writer finds that only when it writes the texts of all cells, after the last row.
    #
    # @raise [ArgumentError]
    # @api private
    #: (String text) -> void
    def self.check_cell_text_encoding!(text)
      return if Ooxml::Utils.utf8_text(text).valid_encoding?

      raise ArgumentError, "Cell text #{text[0, 60].inspect} has bytes that are no characters in UTF-8"
    end

    # Whole numbers up to this one have a short text, which a comparison of two small Integers tells.
    SMALL_NUMBER = 4_611_686_018_427_387_903
    # The longest text of a number that Excel reads. It does not open a file with a longer one.
    MAX_NUMBER_TEXT = 254

    # Returns the text that a cell holds an Integer or a BigDecimal as: its digits, or if there are more than
    # Excel reads, those of the nearest Float. A number that no Float is near to keeps its digits.
    #
    # @api private
    #: (Integer | BigDecimal number) -> String
    def self.number_text(number)
      text = number.is_a?(Integer) ? number.to_s : number.to_s("F")
      return text if text.size <= MAX_NUMBER_TEXT

      float = number.to_f
      float.finite? ? float.to_s : text
    end

    # Cuts +text+ to the whole characters that fit in a cell: 32,767 UTF-16 code units, as
    # Excel counts them (ADR 0011). Text of 32,767 bytes or fewer always fits and is returned
    # as is, so most text is not counted. Longer text is returned as a new UTF-8 String.
    #
    # @param text [String]
    # @return [String]
    #: (String text) -> String
    def self.truncate_cell_text(text)
      raise ArgumentError, "truncate_cell_text takes a String, got #{text.inspect}" unless text.is_a?(String)

      return text if text.bytesize <= MAX_CELL_TEXT_LENGTH

      units = text.encode(Encoding::UTF_16LE).byteslice(0, MAX_CELL_TEXT_LENGTH * 2) #: String
      # A cut between the two code units of a character leaves a lone high surrogate.
      units = units.byteslice(0, units.bytesize - 2) unless units.valid_encoding? #: String
      units.encode(Encoding::UTF_8)
    end

    # Returns the name given to a sheet as a String in UTF-8, or nil if none is given.
    #
    # @param name [String, Symbol, nil]
    # @return [String, nil]
    # @raise [ArgumentError] If +name+ is of another type.
    # @api private
    #: (untyped name) -> String?
    def self.sheet_name(name)
      case name
      when nil then nil
      when String, Symbol then -Ooxml::Utils.utf8_text(name.to_s)
      else raise ArgumentError, "sheet name must be a String or a Symbol (got #{name.inspect})"
      end
    end

    # Returns the names that a table without a name does not get, by their keys.
    #
    # @api private
    #: (untyped tables, untyped defined_names) -> Hash[String, bool]
    def self.taken_table_names(tables, defined_names)
      given = tables.flat_map { |table| [table[:name], table[:display_name]] } + defined_names.map { |defined| defined[:name] }
      given.compact.to_h { |name| [excel_name_key(name.to_s), true] }
    end

    # Returns "Table" and the first number from +number+ on with which the name is not in +taken+, and adds it.
    #
    # @api private
    #: (Integer number, Hash[String, bool] taken) -> String
    def self.free_table_name(number, taken)
      number += 1 while taken.key?(excel_name_key("Table#{number}"))
      taken[excel_name_key("Table#{number}")] = true
      "Table#{number}"
    end

    # Returns "Sheet" and the first number from +number+ on with which the name is not in +keys+.
    #
    # @api private
    #: (Integer number, untyped keys) -> String
    def self.free_sheet_name(number, keys)
      number += 1 while keys.key?(excel_name_key("Sheet#{number}"))
      "Sheet#{number}"
    end

    # Sanitizes a worksheet name to ensure it conforms to Excel constraints within 31 characters.
    # Replaces forbidden characters (\ / ? * [ ] : and control characters) and bytes that are no text,
    # replaces leading/trailing apostrophes, and replaces reserved 'History' with 'History_'.
    #
    # @param name [Object] Desired worksheet name.
    # @param replace_char [String] Replacement for invalid characters: one character (one UTF-16 code unit)
    #   that is not forbidden in a sheet name, not an apostrophe, and not whitespace; or "" to drop them.
    # @return [String] Excel-compliant worksheet name.
    # @raise [ArgumentError] if replace_char is anything else.
    #: (untyped name, ?replace_char: String) -> String
    def self.sanitize_sheet_name(name, replace_char: "_")
      valid_replace = replace_char.instance_of?(String) &&
                      !replace_char.match?(FORBIDDEN_SHEET_CHARS) &&
                      !replace_char.include?("'") &&
                      !replace_char.match?(/\s/) &&
                      Ooxml::Utils.utf16_length(replace_char) <= 1
      raise ArgumentError, "Invalid replace_char #{replace_char.inspect} in Xlsxrb.sanitize_sheet_name; pass a single character that a sheet name can hold, or \"\"" unless valid_replace

      raw = Ooxml::Utils.utf8_text(name.to_s).scrub(replace_char).strip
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
      opts.slice(*SPARKLINE_COLOR_KEYS).each { |key, color| opts[key] = Elements::Color.normalize(color) }
      opts
    end

    # Normalizes and validates keyword options for {Elements::SheetProperties}.
    #
    # @param opts [Hash] Raw keyword options from +sheet_properties+ or +sheet_properties=+.
    # @return [Hash{Symbol => Object}] Validated property hash.
    # @raise [ArgumentError] If any unknown keyword is provided, or a value does not match the type
    #   that {Elements::SheetProperties} declares for it.
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_sheet_properties_options(opts)
      Elements::SheetProperties.warn_nested_keywords(opts, "sheet_properties")
      validated = Elements::AttributeTypes.check!(Elements::SheetProperties, Elements::StrictKeywords.normalize(Elements::SheetProperties, reference_text(opts, :sync_ref)))
      SHEET_PROPERTY_PARTS.each_key do |key|
        part = validated[key]
        reject_value("sheet_properties #{key}", "a Hash", part) unless !part || part.is_a?(Hash) || part.is_a?(Elements::MetadataRecord)
        part.each_key { |name| warn_unwritten_keyword(name, nil, "#{key}: of sheet_properties") unless SHEET_PROPERTY_PARTS.fetch(key).include?(name.to_sym) } if part.is_a?(Hash)
      end
      canonical_option!(validated, :sync_ref, "sheet_properties", "cell or range") { |ref| canonical_range(ref) }
      normalize_colors(validated, %i[tab_color])
    end

    OUTLINE_PROPERTY_KEYS = %i[summary_below summary_right show_outline_symbols apply_styles].freeze
    # The deprecated keywords of sheet_properties that hold others, and what each holds.
    SHEET_PROPERTY_PARTS = { outline_properties: OUTLINE_PROPERTY_KEYS, page_setup_properties: %i[fit_to_page auto_page_breaks].freeze }.freeze
    private_constant :SHEET_PROPERTY_PARTS
    SORT_STATE_KEYS = %i[ref sort_conditions conditions column_sort case_sensitive sort_method].freeze
    # The keyword of sort_state that 0.4.0 rejects because conditions: takes the same value.
    SORT_STATE_KEYWORDS = { deprecated: { sort_conditions: :conditions }.freeze }.freeze
    private_constant :SORT_STATE_KEYWORDS

    # Returns the timestamp given to threaded_comment, and warns for the keyword that 0.4.0 rejects.
    #
    # @param created [Time, String, nil] What created: was given.
    # @param created_at [Time, String, nil] What created_at: was given.
    # @return [Time, String, nil]
    # @raise [ArgumentError] If both keywords are given.
    # @api private
    #: (untyped created, untyped created_at) -> untyped
    def self.threaded_comment_created(created, created_at)
      return created if created_at.nil?

      warn_deprecated_keyword(:created_at, :created, "threaded_comment")
      raise ArgumentError, "threaded_comment takes :created or :created_at, not both" unless created.nil?

      created_at
    end

    # Returns a threaded comment as a sheet holds it and a loaded workbook has it, and warns for a
    # value that is not what its keyword takes.
    #
    # @param ref [String] The cell of the comment.
    # @param text [String]
    # @param opts [Hash{Symbol => Object}] The keywords of threaded_comment, with created: and without created_at:.
    # @return [Hash{Symbol => Object}]
    # @api private
    #: (String ref, untyped text, Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def self.threaded_comment_entry(ref, text, opts)
      if text.is_a?(Elements::ThreadedComment)
        opts = object_options(text, opts.merge(created_at: opts[:created]), { author: "Author", resolved: false }, "threaded_comment")
        opts = { **opts.except(:created_at), created: opts[:created_at] }
        text = text.text
      end
      check_option_types(:threaded_comment, { text: text, **opts })
      parent_id = opts[:parent_id]
      warn_value("threaded_comment parent_id", "the GUID of the comment that it answers", parent_id) if parent_id.is_a?(String) && !guid(parent_id).match?(GUID)
      warn_missing_text("The threaded comment on #{ref}", text)
      author = own_value(opts.fetch(:author))
      {
        ref: ref,
        text: own_value(text&.to_s),
        author: author,
        created_at: threaded_comment_time(opts[:created]),
        id: opts[:id].to_s.empty? ? "{#{SecureRandom.uuid.upcase}}" : guid(opts[:id]),
        parent_id: (guid(parent_id) if parent_id),
        resolved: (true if opts[:resolved]),
        author_id: opts[:author_id] || "AD:#{author}",
        provider_id: opts[:provider_id] || "AD"
      }.compact
    end

    # An id of a threaded comment as Excel writes it.
    GUID = /\A\{\h{8}(?:-\h{4}){3}-\h{12}\}\z/

    # Returns +id+ in the form of a GUID in a file, in braces and in capital letters.
    #
    # @api private
    #: (untyped id) -> String
    def self.guid(id)
      "{#{id.to_s.strip.delete_prefix("{").delete_suffix("}").upcase}}"
    end

    # Returns +created+ as the text of the file, the time of the call for nil. A String is written as
    # it is, and one that is no time warns, as does a value of another kind, which is not written.
    #
    # @api private
    #: (untyped created) -> String
    def self.threaded_comment_time(created)
      time = case created
             when DateTime then created.to_time
             when Date then Time.utc(created.year, created.month, created.day)
             when Time then created
             end
      return time.getutc.strftime("%Y-%m-%dT%H:%M:%SZ") if time

      held = created.is_a?(String) ? created : Time.now.utc.strftime("%Y-%m-%dT%H:%M:%SZ")
      known = created.nil? || (created.is_a?(String) && Elements::ThreadedComment.new(created_at: created).created)
      warn_value("threaded_comment created", "a Time, a Date, or a String in ISO 8601", created) unless known
      held
    end

    # What a keyword has as its value when the caller leaves it out, where nil is a value it takes.
    OMITTED = Object.new.freeze #: untyped

    # Returns the outline level given to group_rows or group_columns, 1 without one, and warns for the
    # keyword that 0.4.0 rejects.
    #
    # @param outline_level [Object] What outline_level: was given, or OMITTED.
    # @param level [Object] What level: was given, or OMITTED.
    # @param context [String] The method that took the keywords.
    # @return [Object]
    # @raise [ArgumentError] If both keywords are given.
    # @api private
    #: (untyped outline_level, untyped level, String context) -> untyped
    def self.group_outline_level(outline_level, level, context)
      omitted = outline_level.equal?(OMITTED)
      return omitted ? 1 : outline_level if level.equal?(OMITTED)

      warn_deprecated_keyword(:level, :outline_level, context)
      raise ArgumentError, "#{context} takes :outline_level or :level, not both" unless omitted

      level
    end

    # Warns for a group that is collapsed and not hidden, which 0.4.0 hides.
    #
    # @param collapsed [Object] What collapsed: was given.
    # @param hidden [Object] Whether the group is hidden already.
    # @param kind [String] What the group is of, "rows" or "columns".
    # @return [void]
    # @api private
    #: (untyped collapsed, untyped hidden, String kind) -> void
    def self.warn_collapsed_group(collapsed, hidden, kind)
      return if hidden || !true.equal?(collapsed)

      Deprecation.warn("group_#{kind}(collapsed: true) without hidden: true leaves the #{kind} visible, and will hide them in version 0.4.0. " \
                       "Add hidden: true to hide them, or pass collapsed: true to #{kind.delete_suffix("s")} for the one that stands for a collapsed group.", uplevel: nil)
    end

    # Returns the style given to column or group_columns, and warns for the keyword that 0.4.0 rejects.
    #
    # @param column_style [Object] What column_style: was given.
    # @param style [Object] What style: was given.
    # @param context [String] The method that took the keywords.
    # @return [Object]
    # @raise [ArgumentError] If both keywords are given.
    # @api private
    #: (untyped column_style, untyped style, String context) -> untyped
    def self.column_style(column_style, style, context)
      return column_style if style.nil?

      warn_deprecated_keyword(:style, :column_style, context)
      raise ArgumentError, "#{context} takes :column_style or :style, not both" unless column_style.nil?

      style
    end

    # Returns the keywords of a sort state with Symbol keys, and warns for the one that 0.4.0 rejects.
    #
    # @param opts [Hash] Keywords of sort_state, or the Hash given to sort_state=.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown.
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.sort_state_keywords(opts)
      opts = rename_keywords(symbol_keys(opts), SORT_STATE_KEYWORDS, "sort_state")
      check_option_types(:sort_state, validate_allowed_keywords(opts, allowed: SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState"))
    end

    SPARKLINE_GROUP_KEYS = %i[
      type color_series color_negative color_axis color_markers color_first color_last
      color_high color_low sparklines display_empty_cells_as markers high low first
      last negative manual_max manual_min line_weight display_empty max min
      min_axis_type max_axis_type display_x_axis display_hidden right_to_left
    ].freeze
    # The keywords of sparkline_group that 0.4.0 rejects, and the keyword that replaces each.
    SPARKLINE_GROUP_KEYWORDS = { deprecated: { display_empty: :display_empty_cells_as, max: :manual_max, min: :manual_min }.freeze }.freeze
    private_constant :SPARKLINE_GROUP_KEYWORDS

    # Returns the keywords of a sparkline group with Symbol keys, and warns for the ones that 0.4.0 rejects.
    #
    # @param opts [Hash] Keywords of sparkline_group other than sparklines and type.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown.
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.sparkline_group_keywords(opts)
      opts = rename_keywords(symbol_keys(opts), SPARKLINE_GROUP_KEYWORDS, "sparkline_group")
      opts = validate_allowed_keywords(opts, allowed: SPARKLINE_GROUP_KEYS, context: "Xlsxrb::Elements::SparklineGroup")
      SPARKLINE_GROUP_KEYWORDS.fetch(:deprecated).each do |old, name|
        given = opts.delete(old)
        opts[name] = given if opts[name].nil? && !given.nil?
      end
      # Excel uses the limits of an axis of the type "custom" only, and the color of an axis that it draws.
      opts[:max_axis_type] ||= :custom if opts[:manual_max]
      opts[:min_axis_type] ||= :custom if opts[:manual_min]
      opts[:display_x_axis] = true if opts[:color_axis] && opts[:display_x_axis].nil?
      opts
    end
    DEFAULT_FONT_KEYS = %i[name size sz family charset scheme color bold italic strike underline].freeze
    # The keyword of default_font that 0.4.0 rejects because size: takes the same value.
    DEFAULT_FONT_KEYWORDS = { deprecated: { sz: :size }.freeze }.freeze

    # Returns the options of a default font with Symbol keys, and warns for each value that is not
    # what its option takes: the file holds it as it is, and no color for one that is none.
    #
    # @param name [String, nil] The name given as the first argument.
    # @param size [Numeric, nil] The size given as the second argument.
    # @param opts [Hash] Keywords of default_font.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or an enum has a value that it does not take.
    # @api private
    #: (Hash[untyped, untyped] opts, ?name: untyped, ?size: untyped) -> Hash[Symbol, untyped]
    def self.default_font_options(opts, name: nil, size: nil)
      opts = validate_font_fill_enums!(validate_allowed_keywords(opts, allowed: DEFAULT_FONT_KEYS, context: "default_font", changes: DEFAULT_FONT_KEYWORDS))
      check_option_types(:default_font, { name: name, size: size }.merge(opts))
      warn_value("default_font color", "a color", opts.fetch(:color)) unless color?(opts[:color])
      opts
    end

    # Returns what +default_font:+ of a new workbook was given as the method +default_font+ takes it,
    # and warns for what a file is written without, or with a name that names no font.
    #
    # @param font [String, Symbol, Hash, Elements::Font, nil]
    # @return [Object]
    # @api private
    #: (untyped font) -> untyped
    def self.given_default_font(font)
      case font
      when nil, String, Symbol then font
      when Elements::Font then font.to_h
      when Hash
        font = symbol_keys(font)
        (font.keys - DEFAULT_FONT_KEYS).each { |key| warn_unwritten_keyword(key, nil, "default_font") }
        default_font_options(font.slice(*DEFAULT_FONT_KEYS))
      else
        warn_value("default_font", "a name, a Hash, or a font", font)
        font
      end
    end

    # Returns whether +value+ is one that a color is given as, or nil.
    #
    # @api private
    #: (untyped value) -> bool
    def self.color?(value)
      Elements::Color.normalize(value)
      true
    rescue ArgumentError
      false
    end
    TABLE_KEYS = %i[
      id ref columns name display_name style style_info totals_row_count totals_row_shown
      header_row_count published comment insert_row insert_row_shift
      header_row_dxf_id data_dxf_id totals_row_dxf_id
      header_row_border_dxf_id table_border_dxf_id totals_row_border_dxf_id
      header_row_cell_style data_cell_style totals_row_cell_style connection_id table_type
      auto_filter show_first_column show_last_column show_row_stripes show_column_stripes
      filter_columns sort_state
      header_row_differential_format_id data_differential_format_id totals_row_differential_format_id
      header_row_border_differential_format_id table_border_differential_format_id totals_row_border_differential_format_id
    ].freeze
    # The keywords of a table that name a differential format of the workbook by its index.
    TABLE_FORMAT_KEYS = TABLE_KEYS.grep(/_differential_format_id\z/).freeze
    # The keywords of a table that no file is written with: a new table gets its id from its place, and
    # the others name a connection or a state that only a file which was read has, or a format by an
    # abbreviation of the keyword that is written.
    TABLE_UNWRITTEN_KEYS = %i[
      id published insert_row insert_row_shift header_row_dxf_id data_dxf_id totals_row_dxf_id header_row_border_dxf_id
      table_border_dxf_id totals_row_border_dxf_id connection_id table_type
    ].freeze
    private_constant :TABLE_UNWRITTEN_KEYS
    # The flags of the style of a table. 0.4.0 takes them in +style_info:+ and rejects them next to it.
    TABLE_STYLE_FLAGS = %i[show_first_column show_last_column show_row_stripes show_column_stripes].freeze
    TABLE_COLUMN_KEYS = %i[
      id name unique_name formula data_formula calculated_column_formula totals_row_formula
      totals_row_function totals_row_label data_dxf_id totals_row_dxf_id header_row_dxf_id
      data_cell_style header_row_cell_style totals_row_cell_style
    ].freeze
    TABLE_COLUMN_VALUES = {
      name: %i[text number].freeze, **%i[unique_name totals_row_label data_cell_style header_row_cell_style totals_row_cell_style].to_h { |key| [key, :text] },
      **%i[formula data_formula calculated_column_formula totals_row_formula].to_h { |key| [key, :formula] },
      **%i[header_row_dxf_id data_dxf_id totals_row_dxf_id].to_h { |key| [key, Elements::AttributeTypes::UNSIGNED_INT] }
    }.freeze
    TABLE_STYLE_VALUES = { name: :text, **TABLE_STYLE_FLAGS.to_h { |key| [key, :boolean] } }.freeze
    private_constant :TABLE_COLUMN_VALUES, :TABLE_STYLE_VALUES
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
      line source_rect alpha_modulation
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
      text_tab_stops text_bullet text_level text_paragraphs autofit custom_geometry
      outer_shadow inner_shadow glow soft_edge reflection blur
      from_column from_row to_column to_row
      from_column_offset from_row_offset to_column_offset to_row_offset
      width_emu height_emu
      edit_as published locks_with_sheet prints_with_sheet
      line fill effects font end_paragraph_font paragraph text_body paragraphs
      text_link locks_text no_group no_rotation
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
      width_emu height_emu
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

    # Chart keywords whose names change in 0.4.0, for {rename_keywords}: +renames+ maps the new name
    # to the name the 0.3 series stores, +deprecated+ maps a name that is going away to what replaces
    # it, and +nested+ maps the keyword of a Hash, or of an Array of Hashes, to the table for it.
    CHART_NUMBER_FORMAT_KEYWORDS = { renames: { number_format: :num_fmt }.freeze }.freeze
    CHART_LAYOUT_KEYWORDS = { renames: { width: :w, height: :h, width_mode: :w_mode, height_mode: :h_mode }.freeze }.freeze
    # The keywords of an entry that names what it formats by its index: a data point, a legend
    # entry, a pivot format, a band format.
    CHART_INDEX_KEYWORDS = { renames: { index: :idx }.freeze }.freeze
    CHART_TITLE_KEYWORDS = { nested: { layout: CHART_LAYOUT_KEYWORDS }.freeze }.freeze
    CHART_LEGEND_KEYWORDS = { nested: { layout: CHART_LAYOUT_KEYWORDS, entries: CHART_INDEX_KEYWORDS }.freeze }.freeze
    CHART_PLOT_AREA_KEYWORDS = { nested: { layout: CHART_LAYOUT_KEYWORDS }.freeze }.freeze
    CHART_LABEL_KEYWORDS = {
      renames: {
        number_format: :num_fmt, show_value: :show_val, show_category_name: :show_cat_name, show_series_name: :show_ser_name
      }.freeze
    }.freeze
    CHART_DATA_LABELS_KEYWORDS = {
      **CHART_LABEL_KEYWORDS,
      nested: { labels: { renames: { **CHART_LABEL_KEYWORDS.fetch(:renames), **CHART_INDEX_KEYWORDS.fetch(:renames) }.freeze }.freeze }.freeze
    }.freeze
    CHART_AXIS_KEYWORDS = {
      renames: {
        number_format: :num_fmt, tick_label_position: :tick_lbl_pos, tick_label_skip: :tick_lbl_skip,
        label_alignment: :lbl_algn, label_offset: :lbl_offset, no_multi_level_labels: :no_multi_lvl_lbl,
        display_units: :disp_units
      }.freeze,
      deprecated: { rotation: :label_rotation }.freeze,
      nested: { disp_units: { renames: { custom_unit: :cust_unit }.freeze }.freeze, title: CHART_TITLE_KEYWORDS }.freeze
    }.freeze
    # The chart keywords that give one option of the title or of an axis outside the Hash of the title
    # or of the axis (+cat_axis_num_fmt+, +title_font+), each with the nested form that replaces it.
    CHART_AXIS_PREFIXES = {
      "cat_axis_" => "category_axis", "val_axis_" => "value_axis", "sec_val_axis_" => "secondary_value_axis", "ser_axis_" => "series_axis"
    }.freeze
    CHART_NESTED_NAMES = { "pos" => "position", "scaling_max" => "max", "scaling_min" => "min", "title_fill" => "title_fill_color" }
                         .merge(CHART_AXIS_KEYWORDS.fetch(:renames).to_h { |name, stored| [stored.name, name.name] }).freeze
    # The flat keywords of the line and the fill of a chart part, each with the nested keyword
    # that replaces it.
    CHART_DRAWING_NAMES = {
      "fill_color" => "fill: { color: }", "fill" => "fill: { color: }", "no_fill" => "fill: { none: true }",
      "line_color" => "line: { color: }", "line_width" => "line: { width: }", "line_dash" => "line: { dash: }"
    }.freeze
    # The chart keywords that give the line or the fill of the plot area or of the chart space
    # outside its Hash, by their prefix, each with the keyword of the Hash.
    CHART_AREA_PREFIXES = { "plot_area_" => "plot_area", "chart_" => "chart_space" }.freeze
    # The parts whose +line_width+ is in EMU, where the +width:+ of +line:+ is in points.
    CHART_EMU_WIDTHS = %i[cat_axis_line_width val_axis_line_width sec_val_axis_line_width plot_area_line_width].freeze
    chart_flat_drawing = [] #: Array[[Array[Symbol], Symbol, Symbol]]
    CHART_FLAT_KEYWORDS = CHART_KEYS.each_with_object({}) do |key, flat|
      prefix, part = CHART_AXIS_PREFIXES.merge(CHART_AREA_PREFIXES).find { |start, _| key.start_with?(start) }
      next unless prefix || key.start_with?("title_")

      name = key.to_s.delete_prefix(prefix.to_s)
      name = CHART_NESTED_NAMES.fetch(name, name)
      titled = name.start_with?("title_")
      name = name.delete_prefix("title_")
      next if CHART_AREA_PREFIXES.key?(prefix) && !CHART_DRAWING_NAMES.key?(name)

      path = [part, ("title" if titled)].compact
      chart_flat_drawing << [path.map(&:to_sym), CHART_DRAWING_NAMES.fetch(name)[0, 4].to_sym, key] if CHART_DRAWING_NAMES.key?(name)
      nested = [*path, CHART_DRAWING_NAMES.fetch(name, "#{name}:")].reverse.reduce { |inner, outer| "#{outer}: { #{inner} }" }
      flat[key] = "#{nested}#{", which takes points" if CHART_EMU_WIDTHS.include?(key)}".freeze
    end.freeze
    # The chart keywords that give the line or the fill of a part outside its Hash: the keys that
    # lead to the Hash of the part, +:line+ or +:fill+, and the keyword.
    CHART_FLAT_DRAWING = Ractor.make_shareable(chart_flat_drawing.each(&:freeze))
    private_constant :CHART_AXIS_PREFIXES, :CHART_NESTED_NAMES, :CHART_FLAT_KEYWORDS, :CHART_DRAWING_NAMES, :CHART_AREA_PREFIXES,
                     :CHART_EMU_WIDTHS, :CHART_FLAT_DRAWING
    CHART_TRENDLINE_KEYWORDS = {
      renames: { display_r_squared: :disp_r_sqr, display_equation: :disp_eq }.freeze,
      nested: { label: CHART_NUMBER_FORMAT_KEYWORDS }.freeze
    }.freeze
    CHART_ERROR_BARS_KEYWORDS = { renames: { value_type: :val_type, value: :val }.freeze }.freeze
    CHART_PRINT_KEYWORDS = {
      nested: { page_margins: { renames: { left: :l, right: :r, top: :t, bottom: :b }.freeze }.freeze }.freeze
    }.freeze
    CHART_SERIES_KEYWORDS = {
      renames: {
        category_ref_type: :cat_ref_type, bubble_sizes: :bubble_size_ref,
        categories_cache: :cat_cache, values_cache: :val_cache, bubble_sizes_cache: :bubble_size_cache
      }.freeze,
      read: %i[order chart_type].freeze,
      deprecated: { trendline: :trendlines, error_bars_list: :error_bars, axis: "secondary_axis: true", chart_type: :type }.freeze,
      nested: {
        data_labels: CHART_DATA_LABELS_KEYWORDS, trendline: CHART_TRENDLINE_KEYWORDS, trendlines: CHART_TRENDLINE_KEYWORDS,
        data_points: CHART_INDEX_KEYWORDS, error_bars: CHART_ERROR_BARS_KEYWORDS, error_bars_list: CHART_ERROR_BARS_KEYWORDS
      }.freeze
    }.freeze
    CHART_VIEW3D_KEYWORDS = {
      renames: { rotation_x: :rot_x, rotation_y: :rot_y, height_percent: :h_percent, right_angle_axes: :r_ang_ax }.freeze
    }.freeze
    CHART_DATA_TABLE_KEYWORDS = {
      renames: { show_horizontal_border: :show_horz_border, show_vertical_border: :show_vert_border }.freeze
    }.freeze
    # The keywords of +chart_space:+ that belong to the whole chart and stay keywords of +chart+.
    CHART_SPACE_KEYWORDS = {
      deprecated: {
        style: "style: as a keyword of chart", rounded_corners: "rounded_corners: as a keyword of chart",
        protection: "protection: as a keyword of chart", print_settings: "print_settings: as a keyword of chart"
      }.freeze,
      nested: { print_settings: CHART_PRINT_KEYWORDS }.freeze
    }.freeze
    CHART_KEYWORDS = {
      renames: {
        bar_direction: :bar_dir, show_negative_bubbles: :show_neg_bubbles, series_lines: :ser_lines,
        band_formats: :band_fmts, pivot_formats: :pivot_fmts, split_position: :split_pos, custom_split: :cust_split,
        high_low_lines: :hi_low_lines, show_data_labels_over_max: :show_d_lbls_over_max, frame_no_group: :frame_no_grp
      }.freeze,
      deprecated: {
        first_slice_ang: :first_slice_angle, disp_blanks_as: :display_blanks_as, plot_vis_only: :plot_visible_only, **CHART_FLAT_KEYWORDS,
        view3d: :view_3d, secondary_axis: :secondary_value_axis,
        cat_ref: "series: [{ categories: }]", val_ref: "series: [{ values: }]",
        plot_area_layout: "plot_area: { layout: }", chart_font: "chart_space: { font: }",
        show_legend_key: "data_labels: { show_legend_key: }"
      }.freeze,
      nested: {
        series: CHART_SERIES_KEYWORDS, data_labels: CHART_DATA_LABELS_KEYWORDS, data_table: CHART_DATA_TABLE_KEYWORDS,
        category_axis: CHART_AXIS_KEYWORDS, value_axis: CHART_AXIS_KEYWORDS, secondary_value_axis: CHART_AXIS_KEYWORDS,
        secondary_axis: CHART_AXIS_KEYWORDS, series_axis: CHART_AXIS_KEYWORDS,
        view3d: CHART_VIEW3D_KEYWORDS, view_3d: CHART_VIEW3D_KEYWORDS, chart_space: CHART_SPACE_KEYWORDS,
        title: CHART_TITLE_KEYWORDS, legend: CHART_LEGEND_KEYWORDS, plot_area: CHART_PLOT_AREA_KEYWORDS, plot_area_layout: CHART_LAYOUT_KEYWORDS,
        pivot_fmts: CHART_INDEX_KEYWORDS, band_fmts: CHART_INDEX_KEYWORDS, print_settings: CHART_PRINT_KEYWORDS
      }.freeze
    }.freeze
    # The options of the value objects that hold what a builder call takes, by the call: +known+
    # are the ones that are written besides the attributes of the object, and +unwritten+ the ones that a
    # file gives and that change nothing, each with the keyword to use where there is one. A file gives
    # none of them for a call that has +unread+.
    OBJECT_OPTIONS = {
      chart: { known: (CHART_KEYS | CHART_KEYWORDS.fetch(:renames).keys).freeze, unwritten: {}.freeze }.freeze,
      shape: {
        known: SHAPE_KEYS, unwritten: { width: "width_emu:", height: "height_emu:", left: "from_column:", top: "from_row:", type: nil }.freeze,
        unread: true
      }.freeze,
      conditional_format: {
        known: [].freeze, unwritten: { icon_style: "icon_set: { icon_style: }", colors: "color_scale: { colors: }", color: "data_bar: { color: }" }.freeze
      }.freeze,
      pivot_table: {
        known: ((PIVOT_TABLE_KEYS - %i[sheet]) | %i[first_data_column style_info]).freeze,
        unwritten: { fields: "field_names:", col_fields: "column_fields:", cache_id: nil, page_fields: nil, row_page_count: nil, col_page_count: nil }.freeze
      }.freeze
    }.freeze
    # What the name of an option starts with that a chart holds for a title, an axis, or an area.
    CHART_FLAT_PREFIXES = [*CHART_AXIS_PREFIXES.keys, *CHART_AREA_PREFIXES.keys, "title_"].freeze
    # The options of the line and of the fill, which one Hash gives together, and the options that
    # a part holds under either of two names.
    CHART_OPTION_GROUPS = [
      %i[fill fill_color no_fill].freeze, %i[line_color line_width line_dash no_line].freeze, %i[position pos].freeze, %i[label_rotation rotation].freeze
    ].freeze
    # The options of a chart that are stored under either of two names, each with the other one.
    CHART_OPTION_TWINS = CHART_KEYWORDS.fetch(:deprecated).slice(:first_slice_ang, :disp_blanks_as, :plot_vis_only, :view3d, :secondary_axis).then { |twins| twins.merge(twins.invert) }.freeze
    # The keywords of a series that give one part and a list of them.
    CHART_SERIES_TWINS = { trendline: :trendlines, error_bars: :error_bars_list }.freeze
    private_constant :CHART_SERIES_TWINS, :OBJECT_OPTIONS, :CHART_FLAT_PREFIXES, :CHART_OPTION_GROUPS, :CHART_OPTION_TWINS

    # Returns how a kind of chart part holds its +line:+: +names+ maps a key of +line:+ to the
    # keyword the part stores it under, +points+ says whether the part stores the width in points
    # and not in EMU, +alone+ whether the part writes a width given without a color or a dash,
    # +loose+ whether a +line:+ that is neither a Hash nor a line is left in the part, not written,
    # and +old+ maps each keyword the part stores to the key of +line:+ that replaces it.
    chart_line = lambda do |names, points: true, alone: true, loose: false|
      old = names.to_h do |name, held|
        unit = { width: (", which takes points" unless points), miter_limit: ", which takes percent" }[name]
        [held, name.equal?(:none) ? "line: { none: true }" : "line: { #{name}: }#{unit}"]
      end
      { names: names.freeze, points: points, alone: alone, loose: loose, old: old.freeze }.freeze
    end
    # Returns how a kind of chart part holds its +fill:+, as the lambda above does for a line.
    chart_fill = lambda do |names|
      { names: names.freeze, old: names.to_h { |name, held| [held, name.equal?(:none) ? "fill: { none: true }" : "fill: { color: }"] }.freeze }.freeze
    end
    chart_line_names = { none: :no_line, color: :line_color, width: :line_width, dash: :line_dash }.freeze
    chart_points_line = chart_line.call(chart_line_names)
    chart_emu_line = chart_line.call(chart_line_names, points: false, alone: false)
    chart_space_line = chart_line.call(chart_line_names, alone: false)
    chart_color_fill = chart_fill.call({ color: :fill_color, none: :no_fill })
    chart_axis_fill = chart_fill.call({ color: :fill, none: :no_fill })
    # The line and the fill of a part that has a +c:spPr+ in the schema and none in the writer.
    chart_no_line = chart_line.call({})
    chart_no_fill = chart_fill.call({})
    # Returns the entry of CHART_PARTS for one kind of part: +known+ are the keywords the writer
    # reads from the Hash of the part besides those of its parts, or nil for a part whose
    # keywords are checked elsewhere; +parts+ maps a keyword to the kind of the Hash, or of each
    # Hash of the Array, that it takes; +misplaced+ maps a keyword that is not written to
    # the keyword of the same Hash that is; +line+ and +fill+ are how the part holds
    # its +line:+ and its +fill:+ as the lambdas above return it, nil for a part that takes no
    # such keyword, and +fill+ false for a part with a line and no fill; +old+ adds keywords that
    # 0.4.0 rejects to those of +line+ and +fill+, each with what replaces it; +hashes+ maps a
    # keyword whose value is written only where {written_chart_value?} says so to what is
    # written. +taken+ lists every keyword that is written.
    chart_part_spec = lambda do |known, parts: {}, misplaced: {}, line: nil, fill: nil, old: {}, hashes: {}|
      drawing = [(:line if line), (:fill unless fill.nil?)].compact
      taken = known && (known | parts.keys | drawing).freeze
      old = { **(line || {}).fetch(:old, {}), **(fill || {}).fetch(:old, {}), **old }.freeze
      { parts: parts.freeze, misplaced: misplaced.freeze, line: line, fill: fill, old: old, hashes: hashes.freeze, taken: taken }.freeze
    end
    # Returns the entry of CHART_PARTS for the +line:+ or the +fill:+ of a series, from the keys
    # that the setters of a series take besides those 0.4.0 keeps, each with the key that stays.
    chart_long_keys = lambda do |names|
      old = names.to_h { |long, name| [long, "#{name}:#{", which takes percent" if name.equal?(:miter_limit)}"] }
      chart_part_spec.call(nil, old: old).merge(short: names.freeze).freeze
    end
    chart_boxed = { line: chart_points_line, fill: chart_color_fill }.freeze
    chart_ruled = { line: chart_points_line, fill: false }.freeze
    chart_area_fill = { fill: "fill: { color: }" }.freeze
    chart_rule = %i[no_line line_color line_width line_dash].freeze
    chart_box = %i[fill_color no_fill].concat(chart_rule).freeze
    chart_flags = %i[position show_legend_key show_val show_cat_name show_ser_name show_percent show_bubble_size separator].freeze
    # The types of a series that has a marker in the file.
    CHART_MARKER_TYPES = %i[line line3d scatter radar stock].freeze
    chart_marker_old = {
      marker_symbol: "marker: { symbol: }", marker_size: "marker: { size: }",
      marker_fill: "marker: { fill: { color: } }", marker_no_fill: "marker: { fill: { none: true } }",
      marker_line_color: "marker: { line: { color: } }", marker_line_width: "marker: { line: { width: } }",
      marker_line_dash: "marker: { line: { dash: } }", marker_no_line: "marker: { line: { none: true } }"
    }.freeze
    chart_series_hashes = { line: "line: { color: }", fill: "fill: { color: }", marker: "marker: { symbol: }" }.freeze
    chart_series_line_names = { **chart_line_names, cap: :line_cap, join: :line_join, miter_limit: :line_miter_limit }.freeze
    # The keywords of a marker, converted by {chart_part_drawing}, each with the keyword of the
    # series or the data point that stores it.
    CHART_MARKER_NAMES = {
      symbol: :marker_symbol, size: :marker_size, fill: :marker_fill, fill_color: :marker_fill, no_fill: :marker_no_fill,
      line_color: :marker_line_color, line_width: :marker_line_width, line_dash: :marker_line_dash, no_line: :marker_no_line
    }.freeze
    chart_axis = %i[
      title num_fmt position pos major_gridlines minor_gridlines no_line line_color line_width line_dash fill no_fill min max
      label_rotation orientation delete major_tick_mark minor_tick_mark tick_lbl_pos crosses crosses_at log_base major_unit minor_unit
    ].freeze
    chart_text = { font: :font }.freeze
    chart_axis_parts = { **chart_text, title: :axis_title, major_gridlines: :rule, minor_gridlines: :rule, disp_units: :display_units }.freeze
    chart_axis_drawing = { misplaced: { fill_color: "fill: { color: }" }.freeze, line: chart_emu_line, fill: chart_axis_fill }.freeze
    chart_value_axis = chart_part_spec.call(
      [*chart_axis, :rotation, :cross_between, :disp_units], parts: chart_axis_parts, **chart_axis_drawing
    )
    # The parts of a chart that {chart_part} and {warn_chart_part} look into, by kind, each as
    # the lambda above returns it. The keywords are those the 0.3 series stores. A series also
    # lists +cat_cache+ and +val_cache+, which a loaded series holds, and +line+, +fill+, and
    # +marker+, which +ChartBuilder::SeriesBuilder+ stores. An unknown keyword of a legend, of its
    # layout, or of one of its entries raises where {validate_chart_legend!} checks it. The
    # +line:+ and the +fill:+ of a series are parts for the long names of their keys only.
    CHART_PARTS = Ractor.make_shareable({
                                          chart: chart_part_spec.call(
                                            nil,
                                            parts: {
                                              series: :series, category_axis: :category_axis, value_axis: :value_axis, secondary_value_axis: :value_axis, secondary_axis: :value_axis,
                                              series_axis: :series_axis, title: :title, legend: :legend, plot_area: :plot_area, plot_area_layout: :layout, chart_space: :chart_space,
                                              data_labels: :data_labels, data_table: :data_table, floor: :wall, side_wall: :wall, back_wall: :wall,
                                              drop_lines: :rule, hi_low_lines: :rule, ser_lines: :rule, up_down_bars: :up_down_bars,
                                              pivot_fmts: :pivot_format, band_fmts: :band_format, view_3d: :view_3d, view3d: :view_3d, protection: :protection, print_settings: :print_settings
                                            }
                                          ),
                                          category_axis: chart_part_spec.call(
                                            [*chart_axis, :rotation, :auto, :lbl_algn, :lbl_offset, :tick_lbl_skip, :tick_mark_skip, :no_multi_lvl_lbl, :type, :base_time_unit, :major_time_unit, :minor_time_unit],
                                            parts: chart_axis_parts.except(:disp_units), **chart_axis_drawing
                                          ),
                                          value_axis: chart_value_axis,
                                          series_axis: chart_part_spec.call(
                                            %i[orientation delete position pos major_tick_mark minor_tick_mark tick_lbl_pos tick_lbl_skip tick_mark_skip], line: chart_no_line, fill: chart_no_fill
                                          ),
                                          title: chart_part_spec.call([:text, :rotation, :overlay, *chart_box], parts: { **chart_text, layout: :title_layout }, **chart_boxed),
                                          axis_title: chart_part_spec.call([:text, :rotation, *chart_box], parts: { **chart_text, layout: :title_layout }, **chart_boxed),
                                          title_layout: chart_part_spec.call(%i[x_mode y_mode w_mode h_mode x y w h]),
                                          layout: chart_part_spec.call(%i[target x_mode y_mode w_mode h_mode x y w h]),
                                          legend: chart_part_spec.call(nil, parts: { **chart_text, entries: :legend_entry }, **chart_boxed),
                                          legend_entry: chart_part_spec.call(nil, parts: chart_text),
                                          font: chart_part_spec.call(%i[name size bold italic color]),
                                          plot_area: chart_part_spec.call([:fill, *chart_box], parts: { layout: :layout }, line: chart_emu_line, fill: chart_color_fill, old: chart_area_fill),
                                          chart_space: chart_part_spec.call(
                                            [:fill, :rounded_corners, :style, *chart_box],
                                            parts: { **chart_text, protection: :protection, print_settings: :print_settings }, line: chart_space_line, fill: chart_color_fill, old: chart_area_fill
                                          ),
                                          series: chart_part_spec.call(
                                            %i[name categories values cat_ref val_ref cat_ref_type bubble_size_ref type chart_type grouping order smooth shape invert_if_negative explosion axis secondary_axis cat_cache val_cache name_cache bubble_size_cache],
                                            parts: {
                                              line: :series_line, fill: :series_fill, marker: :marker,
                                              data_points: :data_point, data_labels: :data_labels, trendline: :trendline, trendlines: :trendline,
                                              error_bars: :error_bars, error_bars_list: :error_bars
                                            },
                                            line: chart_line.call(chart_series_line_names, loose: true), fill: chart_color_fill, old: chart_marker_old, hashes: chart_series_hashes
                                          ),
                                          series_line: chart_long_keys.call(chart_series_line_names.invert),
                                          series_fill: chart_long_keys.call({ fill_color: :color, no_fill: :none }),
                                          data_point: chart_part_spec.call(
                                            %i[idx invert_if_negative bubble_3d explosion], parts: { marker: :marker },
                                                                                            line: chart_line.call(chart_line_names, loose: true), fill: chart_color_fill, old: chart_marker_old, hashes: chart_series_hashes
                                          ),
                                          marker: chart_part_spec.call(
                                            %i[symbol size], line: chart_space_line, fill: chart_color_fill, old: chart_area_fill
                                          ),
                                          data_labels: chart_part_spec.call(
                                            [:num_fmt, :show_leader_lines, *chart_flags, *chart_box], parts: { **chart_text, labels: :data_label, leader_lines: :rule }, **chart_boxed
                                          ),
                                          data_label: chart_part_spec.call([:idx, :delete, :text, :num_fmt, *chart_flags, *chart_box], parts: { **chart_text, layout: :label_layout }, **chart_boxed),
                                          label_layout: chart_part_spec.call(%i[x_mode y_mode x y]),
                                          trendline: chart_part_spec.call(
                                            [:name, :type, :order, :period, :forward, :backward, :intercept, :disp_r_sqr, :disp_eq, *chart_rule], parts: { label: :trendline_label }, **chart_ruled
                                          ),
                                          trendline_label: chart_part_spec.call([:text, :num_fmt, *chart_box], parts: { **chart_text, layout: :title_layout }, **chart_boxed),
                                          error_bars: chart_part_spec.call(
                                            [:direction, :bar_type, :val_type, :no_end_cap, :plus, :minus, :val, *chart_box], **chart_boxed
                                          ),
                                          data_table: chart_part_spec.call([:show_horz_border, :show_vert_border, :show_outline, :show_keys, *chart_box], parts: chart_text, **chart_boxed),
                                          wall: chart_part_spec.call(chart_box, line: chart_emu_line, fill: chart_color_fill),
                                          rule: chart_part_spec.call(chart_rule, **chart_ruled),
                                          up_down_bars: chart_part_spec.call([:gap_width], parts: { up_bars: :bar, down_bars: :bar }),
                                          bar: chart_part_spec.call(chart_box, **chart_boxed),
                                          pivot_format: chart_part_spec.call([:idx, *chart_box], parts: { marker: :pivot_marker }, **chart_boxed),
                                          pivot_marker: chart_part_spec.call(%i[symbol size], line: chart_no_line, fill: chart_no_fill),
                                          band_format: chart_part_spec.call([:idx, *chart_box], **chart_boxed),
                                          display_units: chart_part_spec.call(%i[built_in_unit cust_unit], parts: { label: :display_units_label }),
                                          display_units_label: chart_part_spec.call(chart_box, parts: chart_text, **chart_boxed),
                                          view_3d: chart_part_spec.call(%i[rot_x h_percent rot_y depth_percent r_ang_ax perspective]),
                                          protection: chart_part_spec.call(%i[chart_object data formatting selection user_interface]),
                                          print_settings: chart_part_spec.call([], parts: { header_footer: :print_header_footer, page_margins: :print_margins, page_setup: :print_setup }),
                                          print_header_footer: chart_part_spec.call(%i[odd_header odd_footer even_header even_footer first_header first_footer]),
                                          print_margins: chart_part_spec.call(%i[l r t b header footer]),
                                          print_setup: chart_part_spec.call(%i[paper_size first_page_number orientation horizontal_dpi vertical_dpi copies])
                                        })
    # The kinds of chart parts that are written from their keywords only.
    CHART_HASHES = %i[
      series data_point data_labels data_label label_layout trendline trendline_label error_bars data_table wall bar
      pivot_format pivot_marker band_format display_units_label view_3d protection font
      print_settings print_header_footer print_margins print_setup
    ].freeze
    # The kinds of chart parts that true turns on, and the ones whose Hash gives settings of what
    # the chart has anyway, for which another value does nothing.
    CHART_SWITCHES = %i[rule up_down_bars].freeze
    CHART_TITLES = %i[title axis_title].freeze
    CHART_SETTINGS = %i[category_axis value_axis series_axis plot_area layout title_layout chart_space].freeze
    # The types of the numbers and the flags of each kind of chart part, as {Elements::AttributeTypes}
    # takes them: the types of the schema. {ExcelInput} knows the ranges that Excel opens.
    # A rotation is a number here, as 0.4.0 takes it in degrees.
    chart_index = Elements::AttributeTypes::UNSIGNED_INT
    chart_integer = (-2_147_483_648..2_147_483_647)
    chart_typed = ->(type, *names) { names.to_h { |name| [name, type] } }
    chart_axis_types = {
      **chart_typed.call(:number, :min, :max, :crosses_at, :log_base, :major_unit, :minor_unit, :label_rotation, :rotation),
      **chart_typed.call(:boolean, :delete, :auto, :no_multi_lvl_lbl),
      **chart_typed.call(chart_index, :lbl_offset, :tick_lbl_skip, :tick_mark_skip)
    }.freeze
    chart_box_types = chart_typed.call(:number, :x, :y, :w, :h).freeze
    chart_title_types = { rotation: :number, overlay: :boolean, text: :text }.freeze
    chart_label_types = chart_typed.call(
      :boolean, :show_legend_key, :show_val, :show_cat_name, :show_ser_name, :show_percent, :show_bubble_size, :show_leader_lines, :delete
    ).merge(idx: chart_index, text: :text, separator: :text).freeze
    chart_point_types = {
      **chart_typed.call(:boolean, :smooth, :invert_if_negative, :bubble_3d, :secondary_axis),
      **chart_typed.call(chart_index, :order, :idx, :explosion, :marker_size)
    }.freeze
    CHART_VALUE_TYPES = {
      chart: {
                                                                                      **chart_typed.call(
                                                                                        :boolean, :smooth, :marker, :bubble_3d, :show_neg_bubbles, :wireframe, :vary_colors, :rounded_corners, :plot_visible_only, :plot_vis_only,
                                                                                        :show_d_lbls_over_max, :auto_title_deleted, :frame_hidden, :frame_no_grp, :published, :locks_with_sheet, :prints_with_sheet
                                                                                      ),
                                                                                      **chart_typed.call(chart_index, :gap_width, :gap_depth, :first_slice_angle, :hole_size, :second_pie_size, :bubble_scale, :style),
        **chart_typed.call(:string, :name, :description, :frame_title, :frame_macro), overlap: chart_integer, split_pos: :number
      },
      category_axis: chart_axis_types, value_axis: chart_axis_types.except(:auto, :no_multi_lvl_lbl, :lbl_offset, :tick_lbl_skip, :tick_mark_skip),
      series_axis: chart_axis_types.slice(:delete, :tick_lbl_skip, :tick_mark_skip),
      title: chart_title_types, axis_title: chart_title_types, legend: chart_title_types, legend_entry: chart_label_types,
      title_layout: chart_box_types, layout: chart_box_types, label_layout: chart_box_types.slice(:x, :y).freeze,
      font: { name: :text, size: :number, bold: :boolean, italic: :boolean },
      series: chart_point_types, data_point: chart_point_types, data_labels: chart_label_types, data_label: chart_label_types,
      trendline: {
                                                             **chart_typed.call(chart_index, :order, :period), **chart_typed.call(:number, :forward, :backward, :intercept),
        **chart_typed.call(:boolean, :disp_r_sqr, :disp_eq), name: :text
      },
      trendline_label: { text: :text },
      error_bars: { no_end_cap: :boolean, val: :number, plus: :text, minus: :text },
      data_table: chart_typed.call(:boolean, :show_horz_border, :show_vert_border, :show_outline, :show_keys),
      up_down_bars: { gap_width: (0..500) }, pivot_format: { idx: chart_index }, pivot_marker: { size: chart_index }, band_format: { idx: chart_index },
      display_units: { cust_unit: :number },
      view_3d: { rot_x: chart_integer, **chart_typed.call(chart_index, :rot_y, :h_percent, :depth_percent, :perspective), r_ang_ax: :boolean },
      protection: chart_typed.call(:boolean, :chart_object, :data, :formatting, :selection, :user_interface),
      print_header_footer: chart_typed.call(:string, :odd_header, :odd_footer, :even_header, :even_footer, :first_header, :first_footer),
      print_margins: chart_typed.call(:number, :l, :r, :t, :b, :header, :footer),
      print_setup: chart_typed.call(chart_index, :paper_size, :first_page_number, :horizontal_dpi, :vertical_dpi, :copies)
    }.each_value(&:freeze).freeze
    # The types without axes, the keywords that a chart and a series have in the file for a series of
    # these types only, and the keywords of a date axis only. A column chart counts as a bar chart.
    CHART_SLICES = %i[pie pie3d doughnut of_pie].freeze
    chart_surfaces = %i[surface surface3d].freeze
    chart_with_axes = %i[bar line area scatter radar bar3d line3d area3d surface surface3d stock bubble].freeze
    CHART_TYPE_KEYWORDS = {
      category_axis: chart_with_axes, value_axis: chart_with_axes, secondary_value_axis: chart_with_axes,
      series_axis: [*chart_surfaces, :bar3d, :line3d, :area3d].freeze, **chart_typed.call(chart_surfaces, :wireframe, :band_fmts),
      **chart_typed.call(%i[bubble].freeze, :bubble_3d, :bubble_scale, :show_neg_bubbles, :size_represents),
      **chart_typed.call(%i[of_pie].freeze, :of_pie_type, :split_type, :split_pos, :cust_split, :second_pie_size),
      **chart_typed.call(%i[line stock].freeze, :hi_low_lines, :up_down_bars), **chart_typed.call(%i[line].freeze, :marker, :smooth),
      grouping: %i[bar line area bar3d line3d area3d].freeze, vary_colors: (chart_with_axes - chart_surfaces - %i[stock]).concat(CHART_SLICES).freeze,
      data_labels: (chart_with_axes - chart_surfaces).concat(CHART_SLICES).freeze, drop_lines: %i[line line3d stock area area3d].freeze,
      bar_dir: %i[bar bar3d].freeze, gap_width: %i[bar bar3d of_pie].freeze, gap_depth: %i[bar3d line3d area3d].freeze, overlap: %i[bar].freeze,
      ser_lines: %i[bar of_pie].freeze, bar_shape: %i[bar3d].freeze, scatter_style: %i[scatter].freeze, radar_style: %i[radar].freeze,
      first_slice_ang: %i[pie doughnut].freeze, hole_size: %i[doughnut].freeze
    }.freeze
    chart_lines = %i[line line3d stock].freeze
    chart_with_trends = %i[bar line area scatter bar3d line3d area3d stock bubble].freeze
    CHART_SERIES_TYPE_KEYWORDS = {
      secondary_axis: chart_with_axes, data_labels: CHART_TYPE_KEYWORDS.fetch(:data_labels), data_points: CHART_TYPE_KEYWORDS.fetch(:data_labels),
      **chart_typed.call(chart_with_trends, :trendline, :trendlines, :error_bars, :error_bars_list),
      **chart_typed.call([*chart_lines, :scatter, :radar].freeze, *CHART_MARKER_NAMES.values),
      smooth: [*chart_lines, :scatter].freeze, invert_if_negative: %i[bar bar3d bubble].freeze, shape: %i[bar bar3d].freeze,
      explosion: CHART_SLICES, bubble_size_ref: %i[bubble].freeze
    }.freeze
    CHART_DATE_KEYWORDS = %i[base_time_unit major_time_unit minor_time_unit major_unit minor_unit].freeze
    # The types whose horizontal axis is a value axis, the keywords of an axis that it takes and a
    # category axis does not, and those of a category axis that it does not take.
    CHART_XY_TYPES = %i[scatter bubble].freeze
    CHART_UNIT_KEYWORDS = %i[major_unit minor_unit].freeze
    CHART_CATEGORY_KEYWORDS = %i[auto lbl_algn lbl_offset tick_lbl_skip tick_mark_skip no_multi_lvl_lbl].freeze
    # The keywords that take a list of parts: +:only+ a list, or +:or_one+ one part too.
    CHART_LISTS = {
      series: :or_one, trendlines: :or_one, error_bars: :or_one,
      error_bars_list: :only, data_points: :only, labels: :only, pivot_fmts: :only, band_fmts: :only
    }.freeze
    # Every keyword of a chart and of its parts that 0.4.0 renames, by the name the 0.3 series stores.
    chart_renames = lambda do |changes|
      changes.fetch(:nested, {}).values.reduce(changes.fetch(:renames, {}).invert) { |names, nested| names.merge(chart_renames.call(nested)) }
    end
    CHART_KEYWORD_NAMES = chart_renames.call(CHART_KEYWORDS).freeze
    private_constant :CHART_PARTS, :CHART_MARKER_NAMES, :CHART_MARKER_TYPES, :CHART_HASHES, :CHART_LISTS, :CHART_KEYWORD_NAMES,
                     :CHART_SWITCHES, :CHART_SETTINGS, :CHART_TITLES, :CHART_VALUE_TYPES, :CHART_SLICES, :CHART_TYPE_KEYWORDS, :CHART_SERIES_TYPE_KEYWORDS, :CHART_DATE_KEYWORDS, :CHART_XY_TYPES, :CHART_UNIT_KEYWORDS, :CHART_CATEGORY_KEYWORDS

    # The width and the height in points of the box that an image of a header or a footer fits into.
    HEADER_IMAGE_BOX = [72, 36].freeze
    # Extensions accepted for a detected format besides its own name.
    IMAGE_EXTENSION_ALIASES = { "jpg" => ["jpeg"].freeze, "tiff" => ["tif"].freeze }.freeze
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
    private_constant :HEADER_IMAGE_BOX, :IMAGE_EXTENSION_ALIASES, :PNG_MAGIC, :JPEG_MAGIC, :GIF87_MAGIC, :GIF89_MAGIC,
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
      return "webp" if bytes.start_with?(RIFF_MAGIC) && bytes.byteslice(8, 4) == WEBP_MAGIC
      return "tiff" if bytes.start_with?(TIFF_LE_MAGIC, TIFF_BE_MAGIC)
      return "wmf" if bytes.start_with?(WMF_ALDUS_MAGIC, WMF_V1_MAGIC, WMF_V2_MAGIC)
      return "emf" if bytes.start_with?(EMF_RECORD_MAGIC) && bytes.byteslice(40, 4) == EMF_SIGNATURE_MAGIC

      head = bytes.byteslice(0, 512).delete_prefix(UTF8_BOM_MAGIC).lstrip
      "svg" if head.start_with?(SVG_TAG_MAGIC) || (head.start_with?(XML_DECL_MAGIC) && head.include?(SVG_TAG_MAGIC))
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
      bytes = case input
              when String then input
              when Pathname then input.binread
              else input.read if input.respond_to?(:read)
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
      if detected.nil?
        raise ArgumentError, "Unrecognized #{context} data: bytes do not match a supported image format (PNG, JPEG, GIF, BMP, WebP, TIFF, EMF, WMF, SVG). " \
                             "A String is the bytes of the image, not a path; pass a Pathname or File.binread(path) to read a file"
      end

      final_ext = if extension.nil?
                    detected
                  else
                    normalized_ext = extension.to_s.delete_prefix(".").downcase
                    raise ArgumentError, "Invalid image extension: #{extension.inspect}" unless Elements::Image::MIME_TYPES.key?(normalized_ext)

                    accepted = [detected, *IMAGE_EXTENSION_ALIASES[detected]]
                    raise ArgumentError, "Image extension #{extension.inspect} does not match detected image format #{detected.inspect}" unless accepted.include?(normalized_ext)

                    normalized_ext
                  end

      [final_ext, Elements::Image::MIME_TYPES.fetch(final_ext)]
    end

    # Returns the width and the height of an image in pixels, or nil for a format or a file that does
    # not tell them at a known place.
    #
    # @param data [String] Raw binary image bytes.
    # @return [Array(Integer, Integer), nil]
    # @api private
    #: (String data) -> Array[Integer]?
    def self.image_pixels(data)
      bytes = data.b
      size = case detect_image_format(bytes)
             when "png" then bytes.byteslice(16, 8)&.unpack("N2")
             when "gif" then bytes.byteslice(6, 4)&.unpack("v2")
             when "bmp" then bytes.byteslice(18, 8)&.unpack("l<2")&.map { |side| side&.abs }
             when "jpg" then jpeg_pixels(bytes)
             end
      size if size && size.size == 2 && size.all? { |side| side&.positive? }
    end

    # Returns the width and the height that the frame header of a JPEG image gives, or nil. The
    # segments before it have their length after their marker.
    #
    # @api private
    #: (String bytes) -> Array[untyped]?
    def self.jpeg_pixels(bytes)
      place = 2
      while bytes.getbyte(place) == 0xFF
        marker = bytes.getbyte(place + 1).to_i
        next place += 1 if marker == 0xFF

        # 0xC4, 0xC8, and 0xCC are among the numbers of the frame headers and are none.
        return bytes.byteslice(place + 5, 4)&.unpack("n2")&.reverse if marker.between?(0xC0, 0xCF) && (marker % 4 != 0 || marker == 0xC0)

        length = bytes.byteslice(place + 2, 2)&.unpack1("n")
        return if length.nil? || length < 2

        place += 2 + length
      end
    end

    # Returns the width and the height of an image of a header or a footer in points. One that is
    # given sets the other by the proportions of the image, and an image without both fits into a
    # box of 72 by 36 points.
    #
    # @param data [String] Raw binary image bytes.
    # @param width [Numeric, nil] The width in points.
    # @param height [Numeric, nil] The height in points.
    # @return [Array(Float, Float)]
    # @raise [ArgumentError] If a size is not a positive number.
    # @api private
    #: (String data, ?width: untyped, ?height: untyped) -> Array[Float]
    def self.header_image_size(data, width: nil, height: nil)
      { width: width, height: height }.compact.each do |name, size|
        raise ArgumentError, "header_footer_image #{name}: must be a positive number of points, got #{size.inspect}" unless size.is_a?(Numeric) && size.real? && size.to_f.finite? && size.positive?
      end
      across, down = image_pixels(data) || HEADER_IMAGE_BOX
      scale = [width&./(across.to_f), height&./(down.to_f)].compact.first || HEADER_IMAGE_BOX.zip([across, down]).map { |box, side| box.fdiv(side) }.min
      [width || (across * scale), height || (down * scale)].map { |side| [side.to_f.round(2), 0.75].max }
    end

    # Normalizes a header/footer VML image specification into a canonical Hash.
    #
    # A String +data+ is always treated as raw binary image bytes and never as a file path (ADR 0012).
    #
    # @param data [String, Pathname, IO, StringIO] Non-empty image data or readable source.
    # @param position [Symbol] Header/footer slot (:left_header, :center_header, :right_header,
    #   :left_footer, :center_footer, :right_footer, *_even, *_first).
    # @param extension [String, Symbol, nil] Optional expected image extension; auto-detected when nil.
    # @param width [Numeric, nil] The width in points, as {header_image_size} takes it.
    # @param height [Numeric, nil] The height in points.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +data+ is empty/invalid, unrecognized, mismatches +extension+, or +position+ or a size is invalid.
    #: (untyped data, ?position: Symbol, ?extension: (String | Symbol)?, ?width: Numeric?, ?height: Numeric?) -> Hash[Symbol, untyped]
    def self.normalize_header_footer_image(data, position: :left_header, extension: nil, width: nil, height: nil)
      bytes = read_image_bytes(data, context: "header_footer_image")
      final_ext, content_type = normalize_image_format(bytes, extension: extension, context: "header_footer_image")

      canonical_pos = Elements::Enums.normalize_input!(:header_footer_position, position, name: :position) ||
                      raise(ArgumentError, "Invalid header_footer_image position: #{position.inspect}")
      width, height = header_image_size(bytes, width: width, height: height)

      {
        position: canonical_pos,
        extension: final_ext,
        data: bytes,
        content_type: content_type,
        width: width,
        height: height
      }
    end

    # Symbolizes keys and validates +opts+ against an {Elements::StrictKeywords} metadata class.
    #
    # @param klass [Class] Target Elements metadata class.
    # @param opts [Hash] Raw keyword options.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided, or a value does not match the type
    #   that +klass+ declares for it in ATTRIBUTE_TYPES.
    #: (Class klass, Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.validate_strict_keywords(klass, opts)
      own_texts(Elements::AttributeTypes.check!(klass, Elements::StrictKeywords.normalize(klass, symbol_keys(opts))))
    end

    # Returns the keywords that the DSL was given for a value object whose attributes are renamed in
    # 0.4.0, checked as {validate_strict_keywords} checks them and under the names that the object
    # holds. In a Hash, a keyword under its new name is renamed and one under the name of the 0.3
    # series warns. A value object is taken as it is: its attributes have no other names yet.
    #
    # @param klass [Class] Elements class that declares RENAMED_ATTRIBUTES.
    # @param spec [Hash, Elements::MetadataRecord, nil] Keywords, or a value object to take them from.
    # @param context [String] What the keywords belong to, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, given under both of its names, or of the wrong type.
    # @api private
    #: (Class klass, untyped spec, String context) -> Hash[Symbol, untyped]
    def self.validate_renamed_keywords(klass, spec, context)
      return validate_strict_keywords(klass, spec.to_h) unless spec.is_a?(Hash)

      validate_strict_keywords(klass, rename_keywords(symbol_keys(spec), { renames: klass.const_get(:RENAMED_ATTRIBUTES) }, context))
    end

    # Returns +held+, the format of a sheet, with the options that sheet_format is given. A file has a
    # default row height whenever it has another option, which is 15 points unless one is given, and
    # Excel takes a height that is given only with +custom_height+.
    #
    # @param held [Hash{Symbol => Object}] What the sheet has so far.
    # @param opts [Hash, Elements::SheetFormat, nil] The options; a value object is taken as it is.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
    # @api private
    #: (Hash[Symbol, untyped] held, untyped opts) -> Hash[Symbol, untyped]
    def self.sheet_format_attributes(held, opts)
      given = validate_strict_keywords(Elements::SheetFormat, opts.respond_to?(:to_h) ? opts.to_h : opts)
      format = { **held, **given }.compact
      return format if format.empty?

      custom = given[:default_row_height] && !opts.is_a?(Elements::SheetFormat) ? { custom_height: true } : {}
      { default_row_height: 15.0, **custom, **format }
    end

    # Returns the keywords of +workbook_view+, whose sheets are given by their 0-based indexes or by their names.
    #
    # @param opts [Hash] Keywords of workbook_view, or the Hash given to workbook_view=.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
    # @api private
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.workbook_view_keywords(opts)
      opts = validate_strict_keywords(Elements::WorkbookView, opts)
      opts.slice(:active_sheet_index, :first_sheet_index).each { |key, sheet| check_sheet_index!("workbook_view #{key}", sheet) }
      opts
    end

    # Raises unless +sheet+ names a sheet: its 0-based index, its name, or nil for none.
    #
    # @raise [ArgumentError]
    # @api private
    #: (String what, untyped sheet) -> void
    def self.check_sheet_index!(what, sheet)
      return if sheet.nil? || Elements::AttributeTypes.match?([0.., :text], sheet)

      reject_value(what, "the 0-based index of a sheet, or its name", sheet)
    end

    # Returns the attributes in +spec+, a Hash or a value object given to a writer such as
    # +freeze_pane=+, with Symbol keys and checked against the attributes of +klass+.
    #
    # @param klass [Class] Elements class of the setting.
    # @param spec [Hash, Elements::MetadataRecord]
    # @param context [String] Name of the writer, for messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +spec+ is of another type, or has an unknown key or a value of the wrong type.
    # @api private
    #: (Class klass, untyped spec, String context) -> Hash[Symbol, untyped]
    def self.setting_attributes(klass, spec, context)
      raise ArgumentError, "#{context} takes a Hash or an instance of #{klass} (got #{spec.inspect})" if spec.is_a?(Array) || !spec.respond_to?(:to_h)

      validate_strict_keywords(klass, spec.to_h)
    end

    # Returns the attributes of a frozen pane, with the first visible cell and the active pane that
    # follow from the number of frozen rows and columns where they are not given.
    #
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +top_left_cell+ is not a cell or +active_pane+ is not a pane.
    # @api private
    #: (?row: Integer?, ?column: (Integer | String | Symbol)?, ?top_left_cell: (String | Symbol)?, ?active_pane: (Symbol | String)?) -> Hash[Symbol, untyped]
    def self.freeze_pane_attributes(row: nil, column: nil, top_left_cell: nil, active_pane: nil)
      top_left_cell = cell_ref!(top_left_cell, context: "freeze_pane top_left_cell") unless top_left_cell.nil?
      row ||= 0
      reject_value("freeze_pane row", "a number of rows, an Integer", row) unless row.instance_of?(Integer)
      warn_unwritten_value("row: #{row} of a freeze_pane freezes no row") if row.negative?
      column = column ? Elements::Cell._column_index(column) : 0
      default_pane = if column.positive? && row.positive?
                       :bottom_right
                     elsif column.positive?
                       :top_right
                     else
                       :bottom_left
                     end
      {
        row: row,
        column: column,
        top_left_cell: top_left_cell || "#{Elements::Cell._column_letter(column)}#{row + 1}",
        active_pane: Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) || default_pane
      }
    end

    # Returns the attributes of a split pane.
    #
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If +top_left_cell+ is not a cell, or +active_pane+ or +state+ is not a value of its kind.
    # @api private
    #: (?x_split: Numeric?, ?y_split: Numeric?, ?top_left_cell: (String | Symbol)?, ?active_pane: (Symbol | String)?, ?state: (Symbol | String)?) -> Hash[Symbol, untyped]
    def self.split_pane_attributes(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil, state: nil)
      top_left_cell = cell_ref!(top_left_cell, context: "split_pane top_left_cell") unless top_left_cell.nil?
      { x_split: x_split || 0, y_split: y_split || 0 }.each do |key, split|
        form = value_form(Elements::AttributeTypes::NON_NEGATIVE, split) or next
        reject_value("split_pane #{key}", form, split) unless split.is_a?(Numeric)
        warn_value("split_pane #{key}", form, split)
      end
      entry = {
        x_split: x_split || 0,
        y_split: y_split || 0,
        top_left_cell: top_left_cell,
        state: Elements::Enums.normalize_input!(:pane_state, state, name: :state) || :split
      } #: Hash[Symbol, untyped]
      entry[:active_pane] = Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) if active_pane
      entry
    end

    # Returns the selections of a sheet, +current+, with +selection+ in the place of the one of the
    # same pane. One selection is a Hash, and several are an Array of them, as +selection=+ takes them.
    #: ((Hash[Symbol, untyped] | Array[Hash[Symbol, untyped]])? current, Hash[Symbol, untyped] selection) -> (Hash[Symbol, untyped] | Array[Hash[Symbol, untyped]])
    def self.with_selection(current, selection)
      pane = selection[:pane] || :top_left
      held = [current].flatten.compact
      others = held.reject { |other| (other[:pane] || :top_left) == pane }
      if others.size < held.size
        Deprecation.warn("A second selection for the pane #{pane.inspect} is deprecated; give the cell and the range in one call, " \
                         "or replace the selections with selection = { ... }. It will raise ArgumentError in version 0.4.0.", uplevel: nil)
      end
      others.empty? ? selection : [*others, selection]
    end

    # Returns the attributes of the selection of a pane given to +selection=+.
    #
    # @param spec [Hash, Elements::Selection]
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If a reference is invalid, +pane+ is not a pane, or a key is unknown.
    # @api private
    #: (untyped spec) -> Hash[Symbol, untyped]
    def self.selection_attributes(spec)
      attributes = validate_enum_fields!(setting_attributes(Elements::Selection, spec, "selection="), { pane: :pane })
      active_cell, sqref = attributes.values_at(:active_cell, :sqref)
      attributes[:active_cell] = cell_ref!(active_cell, context: "selection active_cell") unless active_cell.nil?
      attributes[:sqref] = sqref!(sqref, context: "selection") unless sqref.nil?
      attributes
    end

    # Returns +hash+ with a Symbol for each key that is a String. Another key is no name of a
    # keyword; it stays, for the check of the keywords to name it.
    #
    # @param hash [Hash] Raw keyword options.
    # @return [Hash]
    # @api private
    #: (Hash[untyped, untyped] hash) -> Hash[untyped, untyped]
    def self.symbol_keys(hash)
      hash.transform_keys { |key| key.is_a?(String) ? key.to_sym : key }
    end

    # Symbolizes keys and validates that every key in +opts+ belongs to +allowed+.
    #
    # @param opts [Hash] Raw keyword options.
    # @param allowed [Array<Symbol>] Permitted keyword symbols.
    # @param context [String] Context label used in error messages.
    # @param aliases [Hash{Symbol => Symbol, String}] Deprecated/renamed keys to hint when rejected, with a name or a text.
    # @param changes [Hash, nil] Keywords whose names change in 0.4.0, as {rename_keywords} takes them;
    #   the result has them under the names the 0.3 series stores, which are the names in +allowed+.
    # @param renamed [Hash, nil] Such changes for keywords that the caller has renamed already: they
    #   are not renamed and do not warn again, and a misspelled keyword is answered with a new name.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts, allowed: Array[Symbol], context: String, ?aliases: Hash[Symbol?, Symbol | String], ?changes: Hash[Symbol, untyped]?, ?renamed: Hash[Symbol, untyped]?) -> Hash[Symbol, untyped]
    def self.validate_allowed_keywords(opts, allowed:, context:, aliases: {}, changes: nil, renamed: changes)
      opts = symbol_keys(opts)
      opts = rename_keywords(opts, changes, context) if changes
      opts.each_key do |key|
        next if allowed.include?(key)

        message = "unknown keyword: #{key.inspect} for #{context}"
        if (replacement = aliases[key])
          message << "; use #{replacement.is_a?(Symbol) ? replacement.inspect : replacement}"
        elsif (suggestion = closest_name(key, renamed ? current_keywords(allowed, renamed) : allowed))
          message << "; did you mean #{suggestion.to_sym.inspect}?"
        end
        raise ArgumentError, message
      end
    end

    # Returns +value+ with the keywords that +changes+ renames stored under the names the 0.3 series
    # uses, in a Hash and in every Hash of an Array, and warns for each keyword that 0.4.0 rejects.
    #
    # @param value [Object] A Hash of keywords, an Array of such Hashes, or a value to return as it is.
    # @param changes [Hash] +:renames+ maps a new name to the name in use, +:deprecated+ maps a name
    #   that is going away to the Symbol or the text of what replaces it, +:nested+ maps a keyword
    #   to the changes for its value, and +:read+ lists the keys by which a part of a loaded workbook is
    #   known: its names are those of the reader, so it does not warn, and it is returned frozen.
    # @param context [String] What the keywords belong to, for messages.
    # @param warn [Boolean] Whether to warn, which is not done for what a reader returns.
    # @return [Object]
    # @raise [ArgumentError] If a keyword is given under both its new name and the name in use.
    # @api private
    #: (untyped value, Hash[Symbol, untyped] changes, String context, ?warn: bool) -> untyped
    def self.rename_keywords(value, changes, context, warn: true)
      return value.map { |item| rename_keywords(item, changes, context, warn: warn) } if value.is_a?(Array)
      return value unless value.is_a?(Hash)

      renames = changes.fetch(:renames, {})
      deprecated = changes.fetch(:deprecated, {})
      nested = changes.fetch(:nested, {})
      read = read_part?(value, changes)
      warn &&= !read
      result = value.each_with_object({}) do |(key, item), renamed|
        name = renames.fetch(key, key)
        replacement = renames.key(key) || deprecated[key]
        warn_deprecated_keyword(key, replacement, context) if warn && replacement
        raise ArgumentError, "#{context} takes #{renames.key(name).inspect} or #{name.inspect}, not both" if renamed.key?(name)

        renamed[name] = nested.key?(name) ? rename_keywords(item, nested.fetch(name), "#{context} #{key}", warn: warn) : item
      end
      read ? result.freeze : result
    end

    # Returns whether +part+ is one that a loaded workbook holds: it is frozen and has the keys that
    # +changes+ lists under +:read+.
    #
    # @api private
    #: (Hash[untyped, untyped] part, Hash[Symbol, untyped] changes) -> bool
    def self.read_part?(part, changes)
      keys = changes[:read]
      return false unless keys

      part.frozen? && keys.all? { |key| part.key?(key) }
    end

    # Warns that the keyword +key+ of +context+ is rejected from 0.4.0, naming +replacement+.
    #
    # @api private
    #: (Symbol key, Symbol | String replacement, String context) -> nil
    def self.warn_deprecated_keyword(key, replacement, context)
      replacement = replacement.inspect unless replacement.is_a?(String)
      Deprecation.warn("keyword #{key.inspect} for #{context} is deprecated; use #{replacement}. It will be rejected in version 0.4.0.", uplevel: nil)
    end

    # Returns the keywords to suggest for a misspelled one: +allowed+ with the names that +changes+
    # renames or deprecates replaced by the new names.
    #
    # @api private
    #: (Array[Symbol] allowed, Hash[Symbol, untyped] changes) -> Array[Symbol]
    def self.current_keywords(allowed, changes)
      renames = changes.fetch(:renames, {})
      allowed - renames.values - changes.fetch(:deprecated, {}).keys + renames.keys
    end

    # Normalizes and validates keyword options for {Elements::AppProperties}, mapping +:application+ to +:app_name+.
    #
    # @param opts [Hash, Elements::AppProperties] Raw application property options, or the object that a workbook holds.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] | Elements::AppProperties opts) -> Hash[Symbol, untyped]
    def self.normalize_app_properties(opts)
      opts = opts.is_a?(Hash) ? rename_keywords(symbol_keys(opts), APP_PROPERTIES_KEYWORDS, "app_properties") : opts.to_h
      mapped = {} #: Hash[Symbol, untyped]
      opts.each do |k, v|
        sym = k.to_sym
        mapped[sym == :application ? :app_name : sym] = v
      end
      { heading_pairs: "an Array of the name and the number of each kind of parts", titles_of_parts: "an Array of names" }.each do |key, form|
        list = mapped[key]
        reject_value("app_properties #{key}", form, list) unless !list || list.is_a?(Array) || (key == :heading_pairs && list.is_a?(Hash))
        warn_value("app_properties #{key}", form, list) if list && !list.to_a.all? { |entry| key == :heading_pairs ? heading_pair?(entry) : Elements::AttributeTypes.match?(:text, entry) }
      end
      check_option_types(:app_properties, Elements::StrictKeywords.normalize(Elements::AppProperties, mapped))
    end

    # Returns whether +entry+ is the name of a kind of parts and their number.
    #
    # @api private
    #: (untyped entry) -> bool
    def self.heading_pair?(entry)
      entry.is_a?(Array) && entry.size == 2 && Elements::AttributeTypes.match?(:text, entry[0]) && Elements::AttributeTypes.match?(Elements::AttributeTypes::UNSIGNED_INT, entry[1])
    end

    # Returns the sheet that the source of a pivot table is on, nil when it names none, and the
    # row, the first, and the last column of its header, or nil for a source that is no range.
    #
    # @param source_ref [String, nil] The source, as {pivot_source_ref!} returns it or as a file gives it.
    # @return [Array(String?, Integer, Integer, Integer), nil]
    # @api private
    #: (String? source_ref) -> [String?, Integer, Integer, Integer]?
    def self.pivot_source_header(source_ref)
      sheet, bang, range = source_ref.to_s.rpartition("!")
      row, left, _, right = parse_merge_bounds(range.delete("$"))
      return unless row && left && right

      [(unquoted_sheet_name(sheet) if bang == "!"), row, left, right]
    end

    # Returns the names that Excel gives the fields of a pivot table, which are the texts of the
    # header cells of its source: a name that is there already gets a number, as in "Total", "Total2".
    # Excel reads the fields again when it opens the file, and empties a pivot table whose names differ.
    #
    # @param source_ref [String, nil] The source of the pivot table.
    # @yield [sheet, row] Asks for the values of a row, by its 0-based index, of the sheet with a name, or of the
    #   sheet of the pivot table for nil.
    # @yieldreturn [Array, nil]
    # @return [Array<String>, nil] nil if a header cell is not known, is empty, or shows a text that is not known here, as a date does.
    # @api private
    #: (String? source_ref) { (String?, Integer) -> Array[untyped]? } -> Array[String]?
    def self.pivot_header_names(source_ref)
      sheet, row, left, right = pivot_source_header(source_ref)
      return unless row && left && right

      values = yield(sheet, row)
      texts = (left..right).map { |column| pivot_header_text(values[column]) if values }
      return if texts.any? { |text| text.nil? || text.empty? }

      seen = {} #: Hash[String, true]
      texts.map do |text|
        name = text.to_s
        number = 1
        name = "#{text}#{number += 1}" while seen.key?(name.downcase)
        seen[name.downcase] = true
        name
      end
    end

    # @api private
    #: (untyped value) -> String?
    def self.pivot_header_text(value)
      case value
      when Elements::Formula then pivot_header_text(value.cached_value)
      when String, Elements::RichText then Ooxml::Utils.utf8_text(value.to_s)
      when Integer, Symbol then value.to_s
      when Float then if value.finite?
                        value.to_i == value ? value.to_i.to_s : value.to_s
                      end
      when true, false then value.to_s.upcase
      end
    end

    # Returns +pivot+, a pivot table as {normalize_pivot_table_options} returns it, with the names of
    # its fields, where it was given before its header was written.
    #
    # @api private
    #: (Hash[Symbol, untyped] pivot, Array[String] names) -> Hash[Symbol, untyped]
    def self.named_pivot_table(pivot, names)
      data_fields = pivot.fetch(:data_fields).map do |field|
        unnamed = field[:name] == pivot_data_field_name(field[:subtotal], field[:field], nil)
        unnamed ? field.merge(name: pivot_data_field_name(field[:subtotal], field[:field], names)) : field
      end
      pivot.merge(field_names: names, data_fields: data_fields)
    end

    # @api private
    #: (Symbol subtotal, Integer index, Array[String]? field_names) -> String
    def self.pivot_data_field_name(subtotal, index, field_names)
      function = Elements::Enums.to_xml(:data_consolidate_function, subtotal).sub(/./, &:upcase)
      "#{function} of #{field_names ? field_names.at(index) : "Field#{index + 1}"}"
    end

    # Resolves a pivot table field given as a 0-based index or as a name in +field_names+.
    #
    # @param field [Integer, String, Symbol] 0-based field index or field name.
    # @param field_names [Array<String>, nil] Optional field names list.
    # @return [Integer]
    # @raise [ArgumentError] If a field name is passed without +field_names+ or is missing from +field_names+.
    #: (untyped field, untyped field_names) -> Integer
    def self.resolve_pivot_field(field, field_names)
      case field when Integer then return field end
      raise ArgumentError, "pivot table field #{field.inspect} is a name; pass field_names: to resolve it" unless field_names

      index = field_names.index(Ooxml::Utils.utf8_text(field.to_s))
      raise ArgumentError, "pivot table field #{field.inspect} is not in field_names #{field_names}" unless index

      index
    end

    # The index that stands for the values among the row and the column fields of a pivot table.
    PIVOT_VALUES_FIELD = -2

    # Returns the row and the column fields of a pivot table with the place of its values: two or
    # more data fields have one, among the columns, or among the rows with +data_on_rows+. Fields
    # that hold it already stay as they are, and so do those of a pivot table with one data field.
    #
    # @api private
    #: (Array[Integer] row_fields, Array[Integer] column_fields, Integer data_fields, untyped data_on_rows) -> [Array[Integer], Array[Integer]]
    def self.pivot_axes(row_fields, column_fields, data_fields, data_on_rows)
      return [row_fields, column_fields] if data_fields < 2 || [*row_fields, *column_fields].include?(PIVOT_VALUES_FIELD)

      data_on_rows ? [[*row_fields, PIVOT_VALUES_FIELD], column_fields] : [row_fields, [*column_fields, PIVOT_VALUES_FIELD]]
    end

    # Returns how many fields a pivot table has: one for each of +field_names+, or for each column
    # of its source. Where neither is known, as for the name of a table, it has the ones it uses.
    #
    # @param source_ref [String, nil] The source range, with or without the name of a sheet.
    # @param field_names [Array<String>, nil]
    # @param used [Array<Integer>] The indexes of the fields that the pivot table uses.
    # @api private
    #: (String? source_ref, Array[String]? field_names, ?Array[Integer] used) -> Integer
    def self.pivot_field_count(source_ref, field_names, used = [])
      return field_names.size if field_names

      _, left, _, right = parse_merge_bounds(source_ref&.slice(/[^!]+\z/)&.delete("$"))
      right ? right - left + 1 : [used.max.to_i + 1, (used - [PIVOT_VALUES_FIELD]).size].max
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
      data_field = case data_field when Hash then data_field else { field: data_field } end
      data_field = validate_allowed_keywords(data_field, allowed: PIVOT_DATA_FIELD_KEYS, context: "pivot_table data_fields", aliases: { fld: :field }, renamed: PIVOT_DATA_FIELD_KEYWORDS)
      field = data_field[:field]
      raise ArgumentError, "pivot table data field #{data_field} needs field:" if field.nil?

      index = resolve_pivot_field(field, field_names)
      data_field = { **data_field, base_field: resolve_pivot_field(data_field[:base_field], field_names) } if text?(data_field[:base_field])
      subtotal = Elements::Enums.normalize_input!(:data_consolidate_function, data_field[:subtotal], name: :subtotal) || :sum
      { name: pivot_data_field_name(subtotal, index, field_names), **data_field.compact, field: index, subtotal: subtotal }
    end

    # Checks that +row_fields:+ or +data_fields:+ of a pivot table is a list.
    #
    # @param key [Symbol] The keyword, for the message.
    # @param fields [Object] What was given for it.
    # @return [void]
    # @raise [ArgumentError] If it is not.
    # @api private
    #: (Symbol key, untyped fields) -> void
    def self.check_pivot_field_list!(key, fields)
      return if pivot_field_list?(fields)

      raise ArgumentError, "pivot_table #{key}: takes an Array of fields, got #{fields.inspect}"
    end

    # Whether +fields+ is a list, as the fields of a pivot table are given.
    #
    # @api private
    #: (untyped fields) -> bool
    def self.pivot_field_list?(fields)
      fields.is_a?(Enumerable) && !fields.is_a?(Hash)
    end

    # Returns the data fields of a pivot table with the keywords that 0.4.0 renames under the names in
    # use, and warns for each one given under the name that 0.4.0 rejects. The DSL takes its data
    # fields through this; the writer resolves the fields a workbook holds without it.
    #
    # @api private
    #: (Array[untyped] data_fields) -> Array[untyped]
    def self.rename_pivot_data_fields(data_fields)
      data_fields.map do |field|
        case field
        when Hash then rename_keywords(symbol_keys(field), PIVOT_DATA_FIELD_KEYWORDS, "pivot_table data_fields")
        else field
        end
      end
    end

    PIVOT_TABLE_STYLE_KEYS = %i[name show_row_headers show_col_headers show_row_stripes show_col_stripes show_last_column].freeze
    # Pivot table keywords whose names change in 0.4.0 (ADR 0039), as {rename_keywords} takes them.
    PIVOT_TABLE_STYLE_KEYWORDS = {
      renames: { show_column_headers: :show_col_headers, show_column_stripes: :show_col_stripes }.freeze
    }.freeze
    # The settings of the cache of a pivot table, which +cache:+ takes, and what the cache of a loaded one has besides them.
    PIVOT_CACHE_SETTINGS = %i[save_data enable_refresh refreshed_by refreshed_version created_version record_count optimize_memory].freeze
    PIVOT_CACHE_CONTENTS = %i[source_type source_ref source_sheet source_name fields records].freeze
    private_constant :PIVOT_CACHE_SETTINGS, :PIVOT_CACHE_CONTENTS
    PIVOT_TABLE_KEYWORDS = {
      renames: { style_info: :pivot_table_style, column_grand_totals: :col_grand_totals, first_data_column: :first_data_col, column_page_count: :col_page_count }.freeze,
      deprecated: {
        col_fields: :column_fields, dest_ref: :destination, **PIVOT_CACHE_SETTINGS.to_h { |key| [:"cache_#{key}", "cache: { #{key}: }".freeze] }
      }.freeze
    }.freeze
    # An item of a field of a pivot table, whose names in the file are letters (ADR 0054).
    PIVOT_ITEM_KEYWORDS = { renames: { index: :x, type: :t }.freeze }.freeze
    private_constant :PIVOT_TABLE_STYLE_KEYS, :PIVOT_TABLE_STYLE_KEYWORDS, :PIVOT_TABLE_KEYWORDS, :PIVOT_ITEM_KEYWORDS

    # Returns the +fields:+ of a pivot table with the keywords of their items under the names in use,
    # and warns for the names that 0.4.0 rejects. An item that is frozen is one of a workbook that was
    # read, whose names its caller did not choose.
    #
    # @api private
    #: (untyped fields) -> untyped
    def self.rename_pivot_items(fields)
      return fields unless fields.is_a?(Array)

      fields.map do |field|
        items = field[:items] if field.is_a?(Hash)
        next field unless items.is_a?(Array)

        field.merge(items: items.map { |item| rename_keywords(item, PIVOT_ITEM_KEYWORDS, "pivot_table fields items", warn: !item.frozen?) })
      end
    end

    # The types of the options of the methods that write what they are given without declaring a type,
    # as {Elements::AttributeTypes} takes them, by the method and by the name the option is held under.
    # A String that is held as it is given has the type +:string+, and one that is converted +:text+.
    option_typed = ->(type, *names) { names.to_h { |name| [name, type] }.freeze }
    option_integer = (-2_147_483_648..2_147_483_647)
    option_hash = {
      algorithm_name: :string, **option_typed.call(:base64, :hash_value, :salt_value), spin_count: Elements::AttributeTypes::UNSIGNED_INT
    }.freeze
    option_drawing = {
      **option_typed.call(:string, :name, :title, :description, :macro),
      **option_typed.call(:boolean, :hidden, :published, :locks_with_sheet, :prints_with_sheet),
      **option_typed.call(:number, :rotation, :line_width)
    }.freeze
    OPTION_TYPES = {
      conditional_format: {
        **option_typed.call(:boolean, :bold, :italic, :stop_if_true, :above_average, :equal_average, :percent, :bottom, :pivot),
        font_name: :string, font_size: (1.0..409.0), text: %i[text number].freeze, **option_typed.call(Elements::AttributeTypes::UNSIGNED_INT, :dxf_id, :rank),
        **option_typed.call(option_integer, :priority, :std_dev)
      }.freeze,
      data_validation: {
        **option_typed.call(:boolean, :allow_blank, :show_input_message, :show_error_message, :hide_drop_down),
        **option_typed.call(:text, *DV_MESSAGE_KEYS), **option_typed.call(:formula, :formula1, :formula2)
      }.freeze,
      sheet_protection: {
        **option_hash,
        **option_typed.call(
          :boolean, :sheet, :allow_objects, :allow_scenarios, :allow_format_cells, :allow_format_columns, :allow_format_rows, :allow_insert_columns,
          :allow_insert_rows, :allow_insert_hyperlinks, :allow_delete_columns, :allow_delete_rows, :allow_select_locked_cells,
          :allow_select_unlocked_cells, :allow_sort, :allow_auto_filter, :allow_pivot_tables
        )
      }.freeze,
      protected_range: { **option_hash, name: :text, security_descriptor: :string }.freeze,
      workbook_protection: {
        **option_hash, **option_hash.transform_keys { |key| :"revisions_#{key}" },
        **option_typed.call(:boolean, :lock_structure, :lock_windows, :lock_revision),
        **option_typed.call(:string, :workbook_password_character_set, :revisions_password_character_set)
      }.freeze,
      core_properties: {
        **option_typed.call(
          :string, :title, :subject, :creator, :keywords, :description, :last_modified_by, :category, :content_status, :language
        ),
        revision: [:string, Elements::AttributeTypes::UNSIGNED_INT].freeze
      }.freeze,
      app_properties: {
                                                                                                         **option_typed.call(:string, :app_name, :app_version, :manager, :company, :hyperlink_base),
        **option_typed.call(:boolean, :scale_crop, :links_up_to_date, :shared_doc, :hyperlinks_changed), doc_security: option_integer
      }.freeze,
      default_font: {
        **option_typed.call(:boolean, :bold, :italic, :strike), **option_typed.call(1.0..409.0, :size, :sz),
        name: :text, family: (0..14), charset: (0..255)
      }.freeze,
      rich_text: {
        **option_typed.call(:boolean, :bold, :italic, :strike, :outline, :shadow, :condense, :extend),
        size: (1.0..409.0), name: :text, family: (0..14), charset: (0..255)
      }.freeze,
      ignored_error: option_typed.call(
        :boolean, :eval_error, :two_digit_text_year, :number_stored_as_text, :formula, :formula_range, :unlocked_formula, :empty_cell_reference,
        :list_data_validation, :calculated_column
      ),
      outline_properties: option_typed.call(:boolean, *OUTLINE_PROPERTY_KEYS),
      table: {
                                                                                                      **option_typed.call(:boolean, :totals_row_shown, *TABLE_STYLE_FLAGS), **option_typed.call(:text, :name, :display_name),
                                                                                                      **option_typed.call(Elements::AttributeTypes::UNSIGNED_INT, :header_row_count, :totals_row_count, *TABLE_FORMAT_KEYS),
        **option_typed.call(:text, :header_row_cell_style, :data_cell_style, :totals_row_cell_style), comment: %i[text number].freeze
      }.freeze,
      comment: { text: %i[text number].freeze, author: :text, visible: :boolean }.freeze,
      hyperlink: { url: :text, **option_typed.call(%i[text number].freeze, :display, :tooltip, :location) }.freeze,
      threaded_comment: { text: %i[text number].freeze, **option_typed.call(:string, :author, :author_id, :provider_id, :parent_id), resolved: :boolean }.freeze,
      defined_name: { hidden: :boolean, sheet: :text, comment: %i[text number].freeze }.freeze,
      cell_style: {
        **option_typed.call(:boolean, :hidden, :custom_builtin), builtin_id: Elements::AttributeTypes::UNSIGNED_INT, i_level: Elements::AttributeTypes::OUTLINE_LEVEL
      }.freeze,
      sort_state: option_typed.call(:boolean, *SORT_STATE_FLAGS),
      sheet: { **option_typed.call(:boolean, :active, :hidden), code_name: :text }.freeze,
      custom_property: { link_target: :string }.freeze,
      image: { **option_drawing, **option_typed.call(:boolean, :no_change_aspect, :no_crop) }.freeze,
      shape: { **option_drawing, text: %i[text number].freeze }.freeze
    }.freeze
    # The types of the options above that no method can write a value of another type for. A value
    # that matches one of these and not its type warns, and any other raises.
    WRITABLE_OPTION_TYPES = {
      table: option_typed.call(%i[number string].freeze, :header_row_count, :totals_row_count),
      image: option_typed.call(%i[number string].freeze, :rotation, :line_width), shape: option_typed.call(%i[number string].freeze, :rotation, :line_width)
    }.freeze
    # The options above that have another name in a message: the one that 0.4.0 keeps.
    OPTION_NAMES = {
      std_dev: :standard_deviation, dxf_id: :differential_format_id, i_level: :outline_level,
      doc_security: :document_security, shared_doc: :shared_document, eval_error: :evaluation_error
    }.freeze
    private_constant :OPTION_TYPES, :WRITABLE_OPTION_TYPES, :OPTION_NAMES

    # Warns for each option of +method+ that is given as a value of another type, which the file
    # then holds as it is, or not at all, and raises for one that cannot be written.
    #
    # @param method [Symbol] A key of OPTION_TYPES.
    # @param options [Hash{Symbol => Object}] The options by the names they are held under.
    # @return [Hash{Symbol => Object}] +options+
    # @raise [ArgumentError] If a value has a type that no file can be written with.
    # @api private
    #: (Symbol method, Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.check_option_types(method, options)
      OPTION_TYPES.fetch(method).each do |key, type|
        value = options[key]
        form = value_form(type, value) or next
        name = "#{method} #{OPTION_NAMES.fetch(key, key)}"
        writable = WRITABLE_OPTION_TYPES.dig(method, key)
        reject_value(name, form, value) if writable && !Elements::AttributeTypes.match?(writable, value)

        warn_value(name, form, value)
      end
      own_texts(options)
    end

    # Returns +options+ with a copy in UTF-8 of each String that the caller could change later, before
    # it is written.
    #
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.own_texts(options)
      return options unless options.any? { |_, value| value.is_a?(String) && !(value.frozen? && value.encoding.equal?(Encoding::UTF_8)) }

      # Binary data is not text, and may be large.
      options.transform_values { |value| value.is_a?(String) && !value.encoding.equal?(Encoding::BINARY) ? own_text(value) : value }
    end

    # Returns +value+ with a copy of each String in its Hashes and Arrays, as {own_texts} makes them.
    #
    # @api private
    #: (untyped value) -> untyped
    def self.own_value(value)
      case value
      when String then value.encoding.equal?(Encoding::BINARY) ? value : own_text(value)
      when Hash then value.transform_values { |item| own_value(item) }
      when Array then value.map { |item| own_value(item) }
      else value
      end
    end

    # @api private
    #: (String text) -> String
    def self.own_text(text)
      -Ooxml::Utils.utf8_text(text)
    rescue EncodingError
      -text
    end

    # Returns one message for each option of +method+ that is held as a value of another type, for
    # {Elements::Workbook#errors}.
    #
    # @param method [Symbol] A key of OPTION_TYPES.
    # @param options [Hash{Symbol => Object}] The options by the names they are held under.
    # @return [Array<String>]
    # @api private
    #: (Symbol method, Hash[Symbol, untyped] options) -> Array[String]
    def self.option_type_problems(method, options)
      OPTION_TYPES.fetch(method).filter_map do |key, type|
        value = options[key]
        next if value.is_a?(Elements::RichText)

        form = value_form(type, value) or next
        "#{method} #{OPTION_NAMES.fetch(key, key)}: takes #{form}, got #{value.inspect}"
      end
    end

    # Returns one message for each number and flag of a chart that is held as a value of another type.
    #
    # @api private
    #: (Elements::Chart chart) -> Array[String]
    def self.chart_type_problems(chart)
      problems = [] #: Array[String]
      each_chart_part(:chart, chart.to_h, "chart") do |kind, part, context|
        part.each do |key, value|
          form = chart_value_form(kind, key, value)
          problems << "#{context} #{chart_value_name(key)}: takes #{form}, got #{value.inspect}" if form
        end
      end
      problems
    end

    # The options of a pivot table that hold others: what each is, what it holds, and both for a message.
    PIVOT_TABLE_SHAPES = Ractor.make_shareable({
                                                 items: [[Hash], Array, "a Hash of an Array for each field"], field_attrs: [[Hash, Array], Hash, "a Hash of a Hash for each field"],
                                                 fields: [[Array], Hash, "an Array of Hashes"], cache: [[Hash], Object, "a Hash"]
                                               })
    # The types of the numbers and the flags of a pivot table, of its data fields, and of its
    # style, as {Elements::AttributeTypes} takes them.
    pivot_typed = ->(type, *names) { names.to_h { |name| [name, type] }.freeze }
    PIVOT_VALUE_TYPES = {
      pivot_table: {
        **pivot_typed.call(
          :boolean, :data_on_rows, :row_grand_totals, :col_grand_totals, :compact, :compact_data, :outline, :outline_data, :show_headers, :show_error, :show_missing,
          :show_multiple_label, :show_data_drop_down, :show_drill, :show_data_tips, :show_member_property_tips, :published, :edit_data, :disable_field_list,
          :visual_totals, :print_drill, :enable_drill, :multiple_field_filters, :item_print_titles, :field_print_titles, :preserve_formatting, :page_over_then_down,
          :apply_number_formats, :apply_border_formats, :apply_font_formats, :apply_pattern_formats, :apply_alignment_formats, :apply_width_height_formats,
          :cache_save_data, :cache_enable_refresh, :cache_optimize_memory
        ),
        **pivot_typed.call(
          Elements::AttributeTypes::UNSIGNED_INT, :indent, :page_wrap, :first_header_row, :first_data_row, :first_data_col, :row_page_count, :col_page_count, :cache_record_count
        ),
        **pivot_typed.call(0..255, :created_version, :updated_version, :min_refreshable_version, :cache_refreshed_version, :cache_created_version)
      }.freeze,
      data_fields: { **pivot_typed.call(Elements::AttributeTypes::UNSIGNED_INT, :num_fmt_id, :base_item), base_field: (-2_147_483_648..2_147_483_647) }.freeze,
      pivot_table_style: pivot_typed.call(:boolean, :show_row_headers, :show_col_headers, :show_row_stripes, :show_col_stripes, :show_last_column)
    }.freeze
    PIVOT_KEYWORD_NAMES = [PIVOT_TABLE_KEYWORDS, PIVOT_TABLE_STYLE_KEYWORDS, PIVOT_DATA_FIELD_KEYWORDS].reduce({}) { |names, changes| names.merge(changes.fetch(:renames).invert) }
                                                                                                       .merge(PIVOT_CACHE_SETTINGS.to_h { |key| [:"cache_#{key}", :"cache #{key}"] }).freeze
    private_constant :PIVOT_TABLE_SHAPES, :PIVOT_VALUE_TYPES, :PIVOT_KEYWORD_NAMES

    # Raises for an option of a pivot table that is not of the kind the writer reads.
    #
    # @param options [Hash{Symbol => Object}] The options of a pivot table; nil stands for one that is not given.
    # @return [void]
    # @raise [ArgumentError] If one of PIVOT_TABLE_SHAPES is of another kind.
    # @api private
    #: (Hash[Symbol, untyped] options) -> void
    def self.check_pivot_table_shapes!(options)
      PIVOT_TABLE_SHAPES.each do |key, (kinds, held, form)|
        value = options[key]
        next if value.nil? || (kinds.any? { |kind| value.is_a?(kind) } && (value.is_a?(Hash) ? value.values : value).all? { |item| (item.nil? && key != :fields) || item.is_a?(held) })

        raise ArgumentError, "pivot_table #{key}: takes #{form}, got #{value.inspect}"
      end
    end

    # Returns the options of a pivot table with the settings in +cache:+ also under the names that the
    # 0.3 series holds them, and warns for a key of it that is no setting. The number of records of
    # a cache that was read counts the records of its own file, so it is left out.
    #
    # @raise [ArgumentError] If a setting is given in +cache:+ and beside it.
    # @api private
    #: (Hash[Symbol, untyped] options) -> Hash[Symbol, untyped]
    def self.with_pivot_cache_settings(options)
      cache = options[:cache] or return options

      cache = symbol_keys(cache)
      cache.except(*PIVOT_CACHE_SETTINGS, *PIVOT_CACHE_CONTENTS).each_key { |key| warn_unwritten_keyword(key, nil, "pivot_table cache") }
      settings = cache.slice(*PIVOT_CACHE_SETTINGS)
      settings.delete(:record_count) if cache.key?(:source_type)
      held = settings.to_h do |key, value|
        name = :"cache_#{key}"
        raise ArgumentError, "pivot_table takes cache: { #{key}: } or #{name.inspect}, not both" if options.key?(name)

        [name, value]
      end
      { **options, **held, cache: cache }
    end

    # Warns for each number and flag of a pivot table that is given as a value of another type, for
    # a +show_data_as:+ that is not the Symbol of a value the file format has, and for items that
    # belong to no field.
    #
    # @param pivot_table [Hash{Symbol => Object}] A pivot table as {normalize_pivot_table_options} returns it.
    # @return [void]
    # @api private
    #: (Hash[Symbol, untyped] pivot_table) -> void
    def self.warn_pivot_table_values(pivot_table)
      warn_pivot_part_values(:pivot_table, pivot_table, "pivot_table")
      warn_pivot_part_values(:pivot_table_style, pivot_table[:pivot_table_style] || {}, "pivot_table style_info")
      pivot_table.fetch(:data_fields).each do |field|
        warn_pivot_part_values(:data_fields, field, "pivot_table data_fields")
        warn_show_data_as(field[:show_data_as])
      end
      %i[cache_id sheet].each { |key| warn_unwritten_keyword(key, nil, "pivot_table") if pivot_table[key] }
      field, = pivot_table.fetch(:items)&.keys&.grep_v(Integer)
      warn_value("pivot_table items", "the 0-based index of a field for each list", field) if field
    end

    # Warns for a +show_data_as:+ of a data field that 0.4.0 rejects: an OOXML token given in place
    # of the canonical Symbol, and a value that the file format does not have.
    #
    # @api private
    #: (untyped shown) -> void
    def self.warn_show_data_as(shown)
      return if shown.nil?

      option = "pivot_table data_fields show_data_as"
      symbols = Elements::Enums.symbols_for(:show_data_as)
      canonical = Elements::Enums.from_xml(:show_data_as, shown)
      if !symbols.include?(canonical)
        warn_value(option, "one of #{symbols.map(&:inspect).join(", ")}", shown)
      elsif !canonical.equal?(shown)
        Deprecation.warn("#{option}: #{shown.inspect} is deprecated; use #{canonical.inspect}. It will be rejected in version 0.4.0.", uplevel: nil)
      end
    end

    # Warns for each value of a pivot table, or of a part of it, that is not of the type PIVOT_VALUE_TYPES gives.
    #
    # @api private
    #: (Symbol kind, Hash[Symbol, untyped] part, String context) -> void
    def self.warn_pivot_part_values(kind, part, context)
      PIVOT_VALUE_TYPES.fetch(kind).each do |key, type|
        value = part[key]
        form = value_form(type, value)
        warn_value("#{context} #{PIVOT_KEYWORD_NAMES.fetch(key, key)}", form, value) if form
      end
    end

    # Normalizes the +style_info:+ option of a pivot table to the Hash the writer reads.
    #
    # @param style [String, Hash, Elements::PivotTableStyleInfo, nil] Style name, or a Hash of the name and the flags of +<pivotTableStyleInfo>+.
    # @return [Hash{Symbol => Object}, nil]
    # @raise [ArgumentError] If +style+ is neither, or the Hash has a key that is not written.
    # @api private
    #: (untyped style) -> Hash[Symbol, untyped]?
    def self.normalize_pivot_table_style(style)
      case style
      when nil then nil
      when String then { name: style }
      when Hash, Elements::PivotTableStyleInfo
        validate_allowed_keywords(style.to_h, allowed: PIVOT_TABLE_STYLE_KEYS, context: "pivot_table style_info", changes: PIVOT_TABLE_STYLE_KEYWORDS)
      else raise ArgumentError, "Invalid style_info: #{style.inspect} (expected a style name String or a Hash)"
      end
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
    # @yield [sheet, row] Asks for the header of the source where no names are given, as {pivot_header_names} does.
    # @return [Hash{Symbol => Object}]
    #: (untyped source_ref, row_fields: untyped, data_fields: untyped, ?column_fields: untyped, ?ref: untyped, ?name: untyped, ?field_names: untyped, ?items: untyped, **untyped opts) ?{ (String?, Integer) -> Array[untyped]? } -> Hash[Symbol, untyped]
    def self.normalize_pivot_table_options(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts, &header)
      opts = validate_allowed_keywords(opts, allowed: PIVOT_TABLE_KEYS, context: "pivot_table", changes: PIVOT_TABLE_KEYWORDS)
      opts[:fields] = rename_pivot_items(opts.fetch(:fields)) if opts.key?(:fields)
      opts = own_value(opts)
      name, data_fields, items = [name, data_fields, items].map { |given| own_value(given) }
      warn_deprecated_keyword(:ref, :destination, "pivot_table") if ref
      check_pivot_field_list!(:row_fields, row_fields)
      check_pivot_field_list!(:data_fields, data_fields)
      check_pivot_table_shapes!({ **opts, items: items })
      opts = with_pivot_cache_settings(opts)
      reject_value("pivot_table field_names", "an Array of names", field_names) unless field_names.nil? || field_names.is_a?(Array)
      opts[:pivot_table_style] = normalize_pivot_table_style(opts.fetch(:pivot_table_style)) if opts.key?(:pivot_table_style)
      source_ref = second_range(pivot_source_ref!(source_ref), opts.delete(:source_ref), "pivot_table") { |given| pivot_source_ref!(given) }
      field_names = field_names&.map { |given| given.is_a?(String) ? Ooxml::Utils.utf8_text(given) : given }
      field_names ||= pivot_header_names(source_ref, &header) if header
      targets = { ref: ref, **opts.slice(:dest_ref, :destination) }.compact.to_h { |key, range| [key, range_ref!(range, context: "pivot_table #{key}")] }
      ref = targets.delete(:ref)
      opts.update(targets)
      # The cell a pivot table is read back at is its +ref+, so destination: is held there too.
      target_ref = ref || opts[:destination] || "E1"
      data_fields = rename_pivot_data_fields(data_fields).map { |field| resolve_pivot_data_field(field, field_names) }
      column_fields ||= opts[:col_fields]
      warn_value("pivot_table column_fields", "an Array of fields", column_fields) unless column_fields.nil? || pivot_field_list?(column_fields)
      row_fields, column_fields = [row_fields, [*column_fields]].map { |fields| fields.map { |field| resolve_pivot_field(field, field_names) } }
      row_fields, column_fields = pivot_axes(row_fields, column_fields, data_fields.size, opts[:data_on_rows])
      pivot_table = {
        source_ref: source_ref, row_fields: row_fields, data_fields: data_fields, column_fields: column_fields,
        ref: target_ref, destination: opts[:dest_ref] || target_ref, name: name, field_names: field_names, items: items
      }.merge(opts)
      warn_pivot_table_values(pivot_table)
      pivot_table
    end
  end
end
