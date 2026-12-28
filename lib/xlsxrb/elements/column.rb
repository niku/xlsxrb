# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Represents column formatting in a worksheet.
    # index is 0-based.
    #
    # @example
    #   col = Elements::Column.new(index: 0, width: 25.0)
    #
    # @api public
    class Column
      include ValueObject
      include DeepFreeze

      value_attributes :index, :width, :hidden, :custom_width, :outline_level, :style_index, :unmapped_data, :errors, :best_fit, :collapsed, :end_index

      # The types that builders check for the options of a column; see {AttributeTypes}.
      ATTRIBUTE_TYPES = {
        width: :number, hidden: :boolean, custom_width: :boolean, collapsed: :boolean, best_fit: :boolean,
        outline_level: AttributeTypes::OUTLINE_LEVEL
      }.freeze # :nodoc:

      # 0-based column index.
      attr_reader :index #: Integer
      # Column width in characters, or nil.
      attr_reader :width #: (Float | Integer)?
      # Grouping/outline level, or nil.
      attr_reader :outline_level #: Integer?
      # Style identifier or inline style, or nil.
      attr_reader :style_index #: (Integer | String | Symbol | Hash[Symbol, untyped])?
      # Preserved OpenXML attributes or elements not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Validation errors recorded for this column.
      attr_reader :errors #: Array[Elements::ValidationError]
      # Optional 0-based inclusive ending column index for column ranges (`<col min max>`).
      attr_reader :end_index #: Integer?

      # @param index [Integer] 0-based column index.
      # @param width [Float, Integer, nil] Column width in characters.
      # @param hidden [Boolean] Whether the column is hidden.
      # @param custom_width [Boolean, nil] Whether the width was set, and not left to the spreadsheet. If nil, it was where there is a width.
      # @param outline_level [Integer, nil] Grouping/outline level.
      # @param style_index [Integer, String, Symbol, Hash, nil] Optional style identifier or inline style.
      # @param unmapped_data [Hash] Additional metadata.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      # @param best_fit [Boolean] Whether the column automatically fits content.
      # @param collapsed [Boolean] Whether the column is collapsed.
      # @param end_index [Integer, nil] Optional 0-based inclusive ending column index for column ranges (`<col min max>`).
      #: (index: Integer, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool?, ?outline_level: Integer | nil, ?style_index: (Integer | String | Symbol | Hash[Symbol, untyped])?, ?unmapped_data: Hash[untyped, untyped], ?errors: Array[Elements::ValidationError | String]?, ?best_fit: bool, ?collapsed: bool, ?end_index: Integer?) -> void
      def initialize(index:, width: nil, hidden: false, custom_width: nil, outline_level: nil,
                     style_index: nil, unmapped_data: EMPTY_HASH, errors: nil, best_fit: false, collapsed: false,
                     end_index: nil)
        @index = index
        @width = width
        @hidden = hidden ? true : false
        @custom_width = if custom_width.nil?
                          !width.nil?
                        else
                          (custom_width ? true : false)
                        end
        @outline_level = outline_level
        @style_index = style_index
        Elements.warn_style_index(self.class, style_index) if Elements.deprecated_style_index?(style_index) && !Deprecation.called_from_library?
        @unmapped_data = unmapped_data
        @errors = (errors ? ValidationError.list(errors) : self.class.validate(index)).freeze
        @best_fit = best_fit ? true : false
        @collapsed = collapsed ? true : false
        @end_index = end_index
        freeze
      end

      # Returns a new Column with specified attributes replaced.
      # A new index is validated again unless +errors:+ is given. A new width counts as set.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Elements::Column]
      # @api public
      #: (**untyped changes) -> Elements::Column
      def with(**changes)
        style_index = changes[:style_index]
        Elements.warn_style_index(self.class, style_index) if Elements.deprecated_style_index?(style_index)
        changes[:custom_width] = nil if changes.key?(:width) && !changes.key?(:custom_width)
        return super unless changes.key?(:index)

        super(errors: nil, **changes)
      end

      # Returns whether the column definition is valid according to OOXML specifications.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns whether the column is hidden.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden
      end

      # Returns whether custom width is set.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_width?
        @custom_width
      end

      # Returns whether best fit is enabled.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def best_fit?
        @best_fit
      end

      # Returns whether the column is collapsed.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def collapsed?
        @collapsed
      end

      # Deconstructs column attributes for pattern matching.
      #
      # @param _keys [Array<Symbol>, nil]
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? _keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(_keys)
        {
          index: index,
          width: width,
          hidden: hidden?,
          custom_width: custom_width?,
          best_fit: best_fit?,
          collapsed: collapsed?,
          outline_level: outline_level,
          style_index: style_index
        }
      end

      # Returns the column letter (e.g. "A", "B", "AA").
      #
      # @return [String]
      # @api public
      #: () -> String
      def column_letter
        Cell._column_letter(index)
      end

      # Returns the style identifier or inline style.
      #
      # @return [Integer, String, Symbol, Hash, nil]
      # @deprecated Removed in 0.4.0. Use {#style_index}.
      # @api public
      #: () -> (Integer | String | Symbol | Hash[Symbol, untyped])?
      def style
        Deprecation.warn("Elements::Column#style is deprecated and will be removed in 0.4.0; use style_index.")
        style_index
      end

      # Returns a Hash mapping column attributes to their values (excluding internal `:errors` and `:unmapped_data`).
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        super.except(:errors, :unmapped_data).freeze
      end

      # Returns whether the column index is within valid OOXML range (0..16383).
      #
      # @param index [Object]
      # @return [Boolean]
      #: (untyped index) -> bool
      def self.valid_index?(index)
        case index
        when Integer
          index >= 0 && index < 16_384
        else
          false
        end
      end

      # Validates column index against OOXML limits.
      #
      # @param index [Integer]
      # @return [Array<Elements::ValidationError>] List of errors.
      # @api private
      #: (untyped index) -> Array[Elements::ValidationError]
      def self.validate(index)
        errs = []
        case index
        when Integer
          if index.negative?
            errs << ValidationError.new(message: "index must be a non-negative Integer (got #{index})")
          elsif index >= 16_384
            errs << ValidationError.new(message: "index must be < 16384 (got #{index}, max column is XFD=16383)")
          end
        else
          errs << ValidationError.new(message: "index must be a non-negative Integer (got #{index.inspect})")
        end
        errs
      end
    end
  end
end
