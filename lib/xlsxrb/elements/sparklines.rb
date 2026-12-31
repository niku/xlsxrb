# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Single sparkline definition (<x14:sparkline>).
    # @api public
    class Sparkline
      include MetadataRecord

      value_attributes :sqref, :formula

      REMOVED_KEYWORDS = { data_ref: "use :formula", f: "use :formula", data: "use :formula", location_ref: "use :sqref", location: "use :sqref" }.freeze
      private_constant :REMOVED_KEYWORDS

      FORMULA_ATTRIBUTES = %i[formula].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Target cell reference displaying the sparkline.
      attr_reader :sqref #: String?
      # Data source formula range reference.
      attr_reader :formula #: String?

      #: (?sqref: String?, ?formula: String?) -> void
      def initialize(sqref: nil, formula: nil)
        @sqref = sqref
        @formula = formula
        freeze
      end
    end

    # Sparkline group (<x14:sparklineGroup>).
    # @api public
    class SparklineGroup
      include MetadataRecord

      value_attributes(
        :type, :color_series, :color_negative, :color_axis, :color_markers,
        :color_first, :color_last, :color_high, :color_low, :sparklines,
        :display_empty_cells_as, :markers, :high, :low, :first, :last, :negative,
        :manual_max, :manual_min, :line_weight,
        :min_axis_type, :max_axis_type, :display_x_axis, :display_hidden, :right_to_left
      )

      REMOVED_KEYWORDS = { display_empty: "use :display_empty_cells_as", max: "use :manual_max", min: "use :manual_min" }.freeze
      private_constant :REMOVED_KEYWORDS

      # Sparkline type (`line`, `column`, or `stacked`).
      attr_reader :type #: (String | Symbol)?
      # Main series color specification.
      attr_reader :color_series #: Elements::Color?
      # Negative point color specification.
      attr_reader :color_negative #: Elements::Color?
      # Horizontal axis color specification.
      attr_reader :color_axis #: Elements::Color?
      # Data marker color specification.
      attr_reader :color_markers #: Elements::Color?
      # First point color specification.
      attr_reader :color_first #: Elements::Color?
      # Last point color specification.
      attr_reader :color_last #: Elements::Color?
      # High point color specification.
      attr_reader :color_high #: Elements::Color?
      # Low point color specification.
      attr_reader :color_low #: Elements::Color?
      # Individual sparklines belonging to this group.
      attr_reader :sparklines #: Array[Elements::Sparkline]
      # How empty cells are plotted (`gap`, `zero`, or `span`).
      attr_reader :display_empty_cells_as #: (String | Symbol)?
      # Explicit vertical axis maximum value.
      attr_reader :manual_max #: (Integer | Float)?
      # Explicit vertical axis minimum value.
      attr_reader :manual_min #: (Integer | Float)?
      # Sparkline stroke weight in points.
      attr_reader :line_weight #: (Integer | Float)?
      # What the vertical axis starts at: the least value of each sparkline (`individual`), of the
      # group (`group`), or `manual_min` (`custom`). nil is `individual`.
      attr_reader :min_axis_type #: (String | Symbol)?
      # What the vertical axis ends at, as `min_axis_type`, with the greatest value and `manual_max`.
      attr_reader :max_axis_type #: (String | Symbol)?

      #: (?type: (String | Symbol)?, ?color_series: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_negative: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_axis: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_markers: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_first: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_last: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_high: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?color_low: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?, ?sparklines: Array[Elements::Sparkline | Hash[Symbol, untyped]]?, ?display_empty_cells_as: (String | Symbol)?, ?markers: bool?, ?high: bool?, ?low: bool?, ?first: bool?, ?last: bool?, ?negative: bool?, ?manual_max: (Integer | Float)?, ?manual_min: (Integer | Float)?, ?line_weight: (Integer | Float)?, ?min_axis_type: (String | Symbol)?, ?max_axis_type: (String | Symbol)?, ?display_x_axis: bool?, ?display_hidden: bool?, ?right_to_left: bool?) -> void
      def initialize(type: nil, color_series: nil, color_negative: nil, color_axis: nil, color_markers: nil, color_first: nil, color_last: nil, color_high: nil, color_low: nil, sparklines: nil, display_empty_cells_as: nil, markers: nil, high: nil, low: nil, first: nil, last: nil, negative: nil, manual_max: nil, manual_min: nil, line_weight: nil, min_axis_type: nil, max_axis_type: nil, display_x_axis: nil, display_hidden: nil, right_to_left: nil)
        @type = Enums.from_xml(:sparkline_type, type)
        @color_series = Color.normalize(color_series)
        @color_negative = Color.normalize(color_negative)
        @color_axis = Color.normalize(color_axis)
        @color_markers = Color.normalize(color_markers)
        @color_first = Color.normalize(color_first)
        @color_last = Color.normalize(color_last)
        @color_high = Color.normalize(color_high)
        @color_low = Color.normalize(color_low)
        @sparklines = (sparklines || []).map do |sparkline|
          case sparkline
          when Sparkline then sparkline
          else Sparkline.new(**sparkline)
          end
        end
        @display_empty_cells_as = Enums.from_xml(:display_empty_cells_as, display_empty_cells_as)
        @markers = markers
        @high = high
        @low = low
        @first = first
        @last = last
        @negative = negative
        @manual_max = manual_max
        @manual_min = manual_min
        @line_weight = line_weight
        @min_axis_type = Enums.from_xml(:sparkline_axis_type, min_axis_type)
        @max_axis_type = Enums.from_xml(:sparkline_axis_type, max_axis_type)
        @display_x_axis = display_x_axis
        @display_hidden = display_hidden
        @right_to_left = right_to_left
        freeze
      end

      # Returns whether the horizontal axis is drawn.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_x_axis?
        @display_x_axis ? true : false
      end

      # Returns whether the values of hidden rows and columns are drawn.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_hidden?
        @display_hidden ? true : false
      end

      # Returns whether the values are drawn from right to left.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def right_to_left?
        @right_to_left ? true : false
      end

      # Returns whether data markers are displayed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def markers?
        @markers ? true : false
      end

      # Returns whether high point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def high?
        @high ? true : false
      end

      # Returns whether low point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def low?
        @low ? true : false
      end

      # Returns whether first point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def first?
        @first ? true : false
      end

      # Returns whether last point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def last?
        @last ? true : false
      end

      # Returns whether negative point markers are highlighted.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def negative?
        @negative ? true : false
      end
    end
  end
end
