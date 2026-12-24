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

      # Initializes the styles container, optionally wrapping an existing styles dictionary.
      #
      # @param initial_hash [Hash, nil] Initial styles dictionary.
      #: (?Hash[untyped, untyped]? initial_hash) -> void
      def initialize(initial_hash = nil)
        @data = initial_hash.is_a?(Hash) ? initial_hash.dup : {}
      end

      # Returns array of font entries from the styles.
      #
      # @return [Array<Elements::Font>]
      # @api public
      #: () -> Array[Elements::Font]
      def fonts
        @fonts ||= (@data[:fonts] || EMPTY_ARRAY).map do |font|
          case font
          when Font then font
          else Font.new(size: font[:sz], vertical_align: font[:vert_align], **font.except(:sz, :vert_align))
          end
        end.freeze
      end

      # Returns array of fill entries from the styles.
      #
      # @return [Array<Elements::Fill>]
      # @api public
      #: () -> Array[Elements::Fill]
      def fills
        @fills ||= (@data[:fills] || EMPTY_ARRAY).map do |f|
          if f.is_a?(Elements::Fill)
            f
          else
            f = f.dup
            f[:pattern_type] ||= f[:pattern] if f.key?(:pattern)
            Elements::Fill.new(**f)
          end
        end.freeze
      end

      # Returns array of border entries from the styles.
      #
      # @return [Array<Elements::Border>]
      # @api public
      #: () -> Array[Elements::Border]
      def borders
        @borders ||= (@data[:borders] || EMPTY_ARRAY).map { |b| b.is_a?(Elements::Border) ? b : Elements::Border.new(**b) }.freeze
      end

      # Returns array of cell format (cellXfs) entries from the styles.
      #
      # @return [Array<Elements::CellXf>]
      # @api public
      #: () -> Array[Elements::CellXf]
      def cell_xfs
        @cell_xfs ||= (@data[:cell_xfs] || EMPTY_ARRAY).map { |x| x.is_a?(Elements::CellXf) ? x : Elements::CellXf.new(**x) }.freeze
      end

      # Returns custom number formats as { numFmtId => formatCode }.
      #
      # @return [Hash<Integer, String>]
      # @api public
      #: () -> Hash[Integer, String]
      def number_formats
        raw = @data[:num_fmts]
        if raw.is_a?(Array)
          raw.to_h { |nf| [nf[:num_fmt_id] || nf["num_fmt_id"], nf[:format_code] || nf["format_code"]] }
        else
          raw || EMPTY_HASH
        end
      end

      # Returns array of differential format (dxf) entries from the styles.
      #
      # @return [Array<Elements::Dxf>]
      # @api public
      #: () -> Array[Elements::Dxf]
      def dxfs
        @dxfs ||= (@data[:dxfs] || EMPTY_ARRAY).map { |d| d.is_a?(Elements::Dxf) ? d : Elements::Dxf.new(**d) }.freeze
      end

      # Returns array of cell style format (cellStyleXfs) entries from the styles.
      #
      # @return [Array<Elements::CellXf>]
      # @api public
      #: () -> Array[Elements::CellXf]
      def cell_style_xfs
        @cell_style_xfs ||= (@data[:cell_style_xfs] || EMPTY_ARRAY).map { |x| x.is_a?(Elements::CellXf) ? x : Elements::CellXf.new(**x) }.freeze
      end

      # Returns array of named cell styles from the styles.
      #
      # @return [Array<Elements::CellStyle>]
      # @api public
      #: () -> Array[Elements::CellStyle]
      def cell_styles
        @cell_styles ||= (@data[:cell_styles] || EMPTY_ARRAY).map { |s| s.is_a?(Elements::CellStyle) ? s : Elements::CellStyle.new(**s) }.freeze
      end

      # Returns table styles configuration dictionary from the styles.
      #
      # @return [Elements::TableStyles]
      # @api public
      #: () -> Elements::TableStyles
      def table_styles
        @table_styles ||= begin
          raw = @data[:table_styles] || EMPTY_HASH
          raw.is_a?(Elements::TableStyles) ? raw : Elements::TableStyles.new(**raw)
        end
      end

      # Returns array of indexed color strings (ARGB hex).
      #
      # @return [Array<String>]
      # @api public
      #: () -> Array[String]
      def indexed_colors
        @data[:indexed_colors] || EMPTY_ARRAY
      end

      # Returns array of MRU (most recently used) color dictionaries.
      #
      # @return [Array<Elements::Color>]
      # @api public
      #: () -> Array[Elements::Color]
      def mru_colors
        @mru_colors ||= (@data[:mru_colors] || EMPTY_ARRAY).map { |c| c.is_a?(Elements::Color) ? c : Elements::Color.new(**c) }.freeze
      end

      # Returns the color palette of the stylesheet.
      #
      # @return [Elements::ColorPalette]
      # @api public
      #: () -> Elements::ColorPalette
      def colors
        @colors ||= begin
          raw = @data[:colors]
          raw.is_a?(ColorPalette) ? raw : ColorPalette.new(**raw)
        end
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
        return nil unless id.is_a?(Integer) && id >= 0

        fills[id]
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
      # @return [Elements::CellXf, nil]
      # @api public
      #: (Integer? id) -> Elements::CellXf?
      def cell_xf(id)
        return nil unless id.is_a?(Integer) && id >= 0

        cell_xfs[id]
      end

      # Looks up a custom format code by numFmtId.
      #
      # @param id [Integer, nil]
      # @return [String, nil]
      # @api public
      #: (Integer? id) -> String?
      def number_format_code(id)
        return nil unless id.is_a?(Integer)

        number_formats[id]
      end

      # Looks up a differential format (dxf) entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::Dxf, nil]
      # @api public
      #: (Integer? id) -> Elements::Dxf?
      def dxf(id)
        return nil unless id.is_a?(Integer) && id >= 0

        dxfs[id]
      end

      # Looks up a cell style format (cellStyleXf) entry by 0-based index.
      #
      # @param id [Integer, nil]
      # @return [Elements::CellXf, nil]
      # @api public
      #: (Integer? id) -> Elements::CellXf?
      def cell_style_xf(id)
        return nil unless id.is_a?(Integer) && id >= 0

        cell_style_xfs[id]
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

      # Converts the styles container to a standard Hash.
      #
      # @return [Hash]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        @data.dup
      end
      alias to_hash to_h

      # Equality check against another Styles.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def ==(other)
        other.is_a?(Styles) && @data == other.data
      end
      alias eql? ==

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

      # The entries the stylesheet was made from, for comparison.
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
        @format_codes ||= begin
          parents = cell_style_xfs
          custom = number_formats
          cell_xfs.map do |xf|
            id = xf.num_fmt_id
            parent = parents.at(xf.xf_id) if (id.nil? || id.zero?) && style_index?(xf.xf_id)
            id = parent.num_fmt_id if parent
            custom[id] || Ooxml::Utils::BUILTIN_NUM_FMT_CODES[id]
          end
        end
      end

      #: () -> Array[Symbol?]
      def format_types
        @format_types ||= format_codes.map { |code| NumberFormatter.format_type(code) }
      end
    end
  end
end
