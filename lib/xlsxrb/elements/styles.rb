# frozen_string_literal: true

# rbs_inline: enabled

require_relative "../number_formatter"
require_relative "../ooxml/utils"

module Xlsxrb
  module Elements
    # Represents the workbook stylesheet definitions (fonts, fills, borders, cellXfs, numFmts, etc.).
    # Encapsulates stylesheet collections, item lookups, and precomputed O(1) number format classifications.
    #
    # @api public
    class Styles
      EMPTY_ARRAY = [].freeze
      EMPTY_HASH = {}.freeze
      TEMPORAL_FORMAT_TYPES = %i[date datetime time].freeze
      private_constant :EMPTY_ARRAY, :EMPTY_HASH, :TEMPORAL_FORMAT_TYPES

      # The entries that are read and written.
      ENTRIES = %i[
        number_formats fonts fills borders cell_formats cell_style_formats cell_styles differential_formats table_styles indexed_colors recent_colors
      ].freeze
      # The entries that version 0.4.0 renamed.
      REMOVED_ENTRIES = {
        num_fmts: :number_formats, cell_xfs: :cell_formats, cell_style_xfs: :cell_style_formats, dxfs: :differential_formats, mru_colors: :recent_colors
      }.freeze
      private_constant :ENTRIES, :REMOVED_ENTRIES

      # Initializes the styles container, optionally wrapping an existing styles dictionary.
      #
      # The entries are +number_formats+, +fonts+, +fills+, +borders+, +cell_formats+, +cell_style_formats+,
      # +cell_styles+, +differential_formats+, +table_styles+, +indexed_colors+, and +recent_colors+.
      # An Elements::ColorPalette for +colors+ gives +indexed_colors+ and +recent_colors+.
      #
      # @param initial_hash [Hash, nil] Initial styles dictionary.
      # @raise [ArgumentError] If an entry has another name.
      #: (?Hash[untyped, untyped]? initial_hash) -> void
      def initialize(initial_hash = nil)
        @data = initial_hash.is_a?(Hash) ? Elements.frozen_value(held_entries(initial_hash)) : EMPTY_HASH
        check_number_formats(@data[:number_formats])
        (@data.keys - ENTRIES).each { |name| DslHelpers.reject_unwritten_keyword(name, nil, "Elements::Styles") }
        # Frozen styles cannot build a collection when it is first read, so each is built here.
        @fonts = build { build_fonts }
        @fills = build { build_fills }
        @borders = build { Worksheet.elements_of(Border, @data[:borders]) }
        @cell_formats = build { Worksheet.elements_of(CellFormat, @data[:cell_formats]) }
        @differential_formats = build { Worksheet.elements_of(DifferentialFormat, @data[:differential_formats]) }
        @cell_style_formats = build { Worksheet.elements_of(CellFormat, @data[:cell_style_formats]) }
        @cell_styles = build { Worksheet.elements_of(CellStyle, @data[:cell_styles]) }
        @table_styles = build { Worksheet.optional_element(TableStyles, @data[:table_styles]) || TableStyles.new }
        @recent_colors = build { Worksheet.elements_of(Color, @data[:recent_colors]) }
        @colors = build { build_colors }
        @format_codes = build { build_format_codes }
        @format_types = build { format_codes.map { |code| NumberFormatter.format_type(code) }.freeze }
        @data = plain_entries
        freeze
      end

      # Returns array of font entries from the styles.
      #
      # @return [Array<Elements::Font>]
      # @api public
      #: () -> Array[Elements::Font]
      def fonts
        built(@fonts)
      end

      # Returns array of fill entries from the styles.
      #
      # @return [Array<Elements::Fill>]
      # @api public
      #: () -> Array[Elements::Fill]
      def fills
        built(@fills)
      end

      # Returns array of border entries from the styles.
      #
      # @return [Array<Elements::Border>]
      # @api public
      #: () -> Array[Elements::Border]
      def borders
        built(@borders)
      end

      # Returns array of cell format (cellXfs) entries from the styles.
      #
      # @return [Array<Elements::CellFormat>]
      # @api public
      #: () -> Array[Elements::CellFormat]
      def cell_formats
        built(@cell_formats)
      end

      # Returns custom number formats as { numFmtId => formatCode }.
      #
      # @return [Hash<Integer, String>]
      # @api public
      #: () -> Hash[Integer, String]
      def number_formats
        case (raw = @data[:number_formats])
        when Array then raw.to_h { |nf| [nf[:number_format_id] || nf["number_format_id"], nf[:format_code] || nf["format_code"]] }.freeze
        else raw || EMPTY_HASH
        end
      end

      # Returns array of differential format (dxf) entries from the styles.
      #
      # @return [Array<Elements::DifferentialFormat>]
      # @api public
      #: () -> Array[Elements::DifferentialFormat]
      def differential_formats
        built(@differential_formats)
      end

      # Returns array of cell style format (cellStyleXfs) entries from the styles.
      #
      # @return [Array<Elements::CellFormat>]
      # @api public
      #: () -> Array[Elements::CellFormat]
      def cell_style_formats
        built(@cell_style_formats)
      end

      # Returns array of named cell styles from the styles.
      #
      # @return [Array<Elements::CellStyle>]
      # @api public
      #: () -> Array[Elements::CellStyle]
      def cell_styles
        built(@cell_styles)
      end

      # Returns table styles configuration dictionary from the styles.
      #
      # @return [Elements::TableStyles]
      # @api public
      #: () -> Elements::TableStyles
      def table_styles
        built(@table_styles)
      end

      # Returns array of indexed color strings (ARGB hex).
      #
      # @return [Array<String>]
      # @api public
      #: () -> Array[String]
      def indexed_colors
        @data[:indexed_colors] || EMPTY_ARRAY
      end

      # Returns the most recently used colors (<mruColors>).
      #
      # @return [Array<Elements::Color>]
      # @api public
      #: () -> Array[Elements::Color]
      def recent_colors
        built(@recent_colors)
      end

      # Returns the color palette of the stylesheet.
      #
      # @return [Elements::ColorPalette]
      # @api public
      #: () -> Elements::ColorPalette
      def colors
        built(@colors)
      end

      # Looks up a font entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::Font, nil]
      # @api public
      #: (Integer? id) -> Elements::Font?
      def font(id)
        return nil unless id.is_a?(Integer) && id >= 0

        fonts[id]
      end

      # Returns the font size in points for the font entry at index id.
      #
      # @param id [Integer, nil]
      # @return [Numeric, nil]
      # @api public
      #: (Integer? id) -> Numeric?
      def font_size(id)
        f = font(id)
        return nil unless f

        sz = f.size
        sz if sz.is_a?(Numeric)
      end

      # Looks up a fill entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::Fill, nil]
      # @api public
      #: (Integer? id) -> Elements::Fill?
      def fill(id)
        return nil unless id.instance_of?(Integer) && id >= 0

        fills.at(id)
      end

      # Looks up a border entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::Border, nil]
      # @api public
      #: (Integer? id) -> Elements::Border?
      def border(id)
        return nil unless id.is_a?(Integer) && id >= 0

        borders[id]
      end

      # Looks up a cell format (cellXf) entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::CellFormat, nil]
      # @api public
      #: (Integer? id) -> Elements::CellFormat?
      def cell_format(id)
        return nil unless id.instance_of?(Integer) && id >= 0

        cell_formats.at(id)
      end

      # Looks up a custom format code by numFmtId.
      #
      # @param id [Integer, nil]
      # @return [String, nil]
      # @api public
      #: (Integer? id) -> String?
      def number_format_code(id)
        return nil unless id.instance_of?(Integer)

        number_formats[id]
      end

      # Looks up a differential format (dxf) entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::DifferentialFormat, nil]
      # @api public
      #: (Integer? id) -> Elements::DifferentialFormat?
      def differential_format(id)
        return nil unless id.instance_of?(Integer) && id >= 0

        differential_formats.at(id)
      end

      # Looks up a cell style format (cellStyleXf) entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::CellFormat, nil]
      # @api public
      #: (Integer? id) -> Elements::CellFormat?
      def cell_style_format(id)
        return nil unless id.instance_of?(Integer) && id >= 0

        cell_style_formats.at(id)
      end

      # Looks up a named cell style entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::CellStyle, nil]
      # @api public
      #: (Integer? id) -> Elements::CellStyle?
      def cell_style(id)
        return nil unless id.is_a?(Integer) && id >= 0

        cell_styles[id]
      end

      # Returns true if the styles container has no registered definitions.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        @data.empty?
      end

      # Converts the styles container to a standard Hash. An entry of a collection has the form that
      # +to_h+ of its element has (+styles.to_h[:fills][0]+ equals +styles.fill(0).to_h+), whatever the
      # styles were made from. An enumeration value is a Symbol, and a value that is not known stays the
      # String of the file.
      #
      # @return [Hash]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        @data
      end

      # Returns the entries of {#to_h} for keyword pattern matching (`in { fonts: }`).
      #
      # @param keys [Array<Symbol>, nil] The keys that the pattern names, or nil for every entry.
      # @return [Hash{Symbol => Object}] A frozen Hash with the entries of {#to_h} under +keys+.
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        return @data if keys.nil?

        @data.slice(*keys).freeze
      end

      # Returns new styles with entries of {#to_h} replaced or added.
      #
      # @example The styles of a workbook with another font name
      #   styles = workbook.styles
      #   workbook.with(styles: styles.with(fonts: styles.fonts.map { |font| font.with(name: "Arial") }))
      #
      # @param changes [Hash{Symbol => Object}] Entries as {#to_h} holds them, or as their readers return them.
      # @return [Elements::Styles] The styles themselves when no change is given.
      # @api public
      #: (**untyped changes) -> Elements::Styles
      def with(**changes)
        return self if changes.empty?

        self.class.new(@data.merge(held_entries(changes)))
      end

      # Equality check against another Styles.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def ==(other)
        other.is_a?(Styles) && @data == other.data
      end

      # Compares as Hash keys are compared: 1 and 1.0 are different keys.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def eql?(other)
        other.is_a?(Styles) && @data.eql?(other.data)
      end

      # Computes hash code based on underlying data.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def hash
        @data.hash
      end

      # Returns the format code string for a given style index.
      #
      # @param style_index [Integer, nil]
      # @return [String, nil]
      # @api public
      #: (Integer? style_index) -> String?
      def number_format(style_index)
        format_codes.at(style_index) if style_index?(style_index)
      end

      # Returns the classified format category (:date, :datetime, :time, :number, :text, :general) for a style index.
      #
      # @param style_index [Integer, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Integer? style_index) -> Symbol?
      def format_type(style_index)
        format_types.at(style_index) if style_index?(style_index)
      end

      # Returns whether the style index represents a date, datetime, or time pattern.
      #
      # @param style_index [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index) -> bool
      def date_format?(style_index)
        TEMPORAL_FORMAT_TYPES.include?(format_type(style_index))
      end

      # Returns whether the style index represents a datetime pattern.
      #
      # @param style_index [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index) -> bool
      def datetime_format?(style_index)
        format_type(style_index) == :datetime
      end

      # Returns whether the style index represents a time pattern.
      #
      # @param style_index [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index) -> bool
      def time_format?(style_index)
        format_type(style_index) == :time
      end

      # Returns whether the style index represents a date-only pattern.
      #
      # @param style_index [Integer, nil]
      # @return [Boolean]
      # @api public
      #: (Integer? style_index) -> bool
      def date_only_format?(style_index)
        format_type(style_index) == :date
      end

      protected

      # The entries as {#to_h} gives them, for comparison.
      #
      # @api private
      attr_reader :data #: Hash[untyped, untyped]

      private

      # Whether +value+ can be an index into cellXfs. A larger Integer is not one, and
      # Array#[] raises RangeError for an Integer that does not fit in a machine word.
      #: (untyped value) -> bool
      def style_index?(value)
        value.instance_of?(Integer) && value.between?(0, 0x7FFFFFFF)
      end

      # The format code of each cellXfs entry. An entry without a number format of its own
      # (none, or General) takes the one of the cellStyleXfs entry that its xfId names.
      #: () -> Array[String?]
      def format_codes
        built(@format_codes)
      end

      #: () -> Array[Symbol?]
      def format_types
        built(@format_types)
      end

      # What a collection of the styles is when building it raised: the class and the message of
      # the error. The reader of the collection raises the error, as it did when the collection was
      # built on first use.
      class Unbuilt # :nodoc:
        attr_reader :error #: [singleton(StandardError), String]

        #: (StandardError error) -> void
        def initialize(error)
          @error = [error.class, error.message.freeze].freeze
          freeze
        end
      end
      private_constant :Unbuilt

      #: () { () -> untyped } -> untyped
      def build
        yield
      rescue StandardError => e
        Unbuilt.new(e)
      end

      #: (untyped collection) -> untyped
      def built(collection)
        raise(*collection.error) if collection.instance_of?(Unbuilt)

        collection
      end

      #: () -> Array[Elements::Font]
      def build_fonts
        (@data[:fonts] || EMPTY_ARRAY).map do |font|
          case font
          when Font then font
          else Font.new(**font)
          end
        end.freeze
      end

      #: () -> Array[Elements::Fill]
      def build_fills
        (@data[:fills] || EMPTY_ARRAY).map do |fill|
          case fill
          when Fill then fill
          else Fill.new(**fill)
          end
        end.freeze
      end

      #: () -> Elements::ColorPalette
      def build_colors
        ColorPalette.new(indexed: @data[:indexed_colors], recent: (recent_colors if @data[:recent_colors]))
      end

      # Returns the entries with each element of the collections as its Hash. A collection that could
      # not be built stays as it was given, and its reader raises the error.
      #: () -> Hash[untyped, untyped]
      def plain_entries
        collections = {
          fonts: @fonts, fills: @fills, borders: @borders, cell_formats: @cell_formats, cell_style_formats: @cell_style_formats,
          cell_styles: @cell_styles, differential_formats: @differential_formats, table_styles: @table_styles, recent_colors: @recent_colors
        } #: Hash[Symbol, untyped]
        @data.to_h do |name, given|
          case collection = (collections[name] unless given.nil?)
          when Array then [name, collection.map(&:to_h).freeze]
          when TableStyles then [name, collection.to_h]
          else [name, given]
          end
        end.freeze
      end

      # Returns +entries+ with the colors of a palette in place of +colors+.
      #: (Hash[untyped, untyped] entries) -> Hash[untyped, untyped]
      def held_entries(entries)
        REMOVED_ENTRIES.each { |old, new| raise ArgumentError, "unknown keyword: #{old.inspect} for #{Styles}; use #{new.inspect}" if entries.key?(old) }
        if entries.key?(:colors)
          palette = entries[:colors]
          palette = ColorPalette.new(**palette) unless palette.is_a?(ColorPalette)
          entries = { indexed_colors: palette.indexed, recent_colors: palette.recent }.merge(entries.except(:colors))
        end
        entries
      end

      # Checks that each entry in a list of number formats has the form of one.
      #
      # @raise [ArgumentError] If one does not.
      #: (untyped formats) -> void
      def check_number_formats(formats)
        return unless formats.is_a?(Array)

        unread = formats.reject { |format| format.is_a?(Hash) && %i[number_format_id format_code].none? { |key| (format[key] || format[key.name]).nil? } }
        return if unread.empty?

        raise ArgumentError, "Elements::Styles number_formats: takes a Hash of format codes by their id, such as { 164 => \"0.000\" }, got #{unread.first.inspect}"
      end

      #: () -> Array[String?]
      def build_format_codes
        parents = cell_style_formats
        custom = number_formats
        cell_formats.map do |xf|
          id = xf.number_format_id
          parent = parents.at(xf.cell_style_format_id) if (id.nil? || id.zero?) && style_index?(xf.cell_style_format_id)
          id = parent.number_format_id if parent
          custom[id] || Ooxml::Utils::BUILTIN_NUM_FMT_CODES[id]
        end.freeze
      end
    end
  end
end
