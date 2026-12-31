# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # The point where a color scale or an icon set of a conditional format changes, or an end of a data bar (<cfvo>).
    #
    # @example
    #   threshold = Elements::ConditionalFormatThreshold.new(type: :percent, value: 50)
    #   threshold.value                  #=> "50"
    #   threshold.greater_than_or_equal? #=> true
    #
    # @api public
    class ConditionalFormatThreshold
      include MetadataRecord
      include PartKeywords

      value_attributes :type, :value, :greater_than_or_equal

      # How the value is read: +:number+, +:percent+, +:percentile+, +:formula+, +:min+, or +:max+. A name that is not in
      # the schema is kept as the String a file gave.
      attr_reader :type #: (Symbol | String)?
      # Number or formula as text, or nil for +:min+ and +:max+.
      attr_reader :value #: String?

      # @param type [Symbol, String, nil] How the value is read, by the names that {#type} has.
      # @param value [String, Numeric, nil] Number or formula; kept as a String.
      # @param greater_than_or_equal [Boolean, nil] false for a threshold that its own value does not reach.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?type: (Symbol | String)?, ?value: untyped, ?greater_than_or_equal: bool?) -> void
      def initialize(type: nil, value: nil, greater_than_or_equal: nil)
        @type = Enums.from_xml(:cfvo_type, type)
        @value = value&.to_s
        @greater_than_or_equal = greater_than_or_equal
        freeze
      end

      # Returns whether a cell that is equal to the threshold is above it (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def greater_than_or_equal?
        @greater_than_or_equal.nil? || @greater_than_or_equal ? true : false
      end
    end

    # The color scale of a conditional format (<colorScale>): a color for each of its thresholds.
    #
    # @example
    #   s.conditional_format("A1:A9", color_scale: { colors: %w[F8696B 63BE7B] })
    #   scale = s.conditional_formats.last.color_scale
    #   scale.colors.map(&:rgb)      #=> ["FFF8696B", "FF63BE7B"]
    #   scale.thresholds.map(&:type) #=> [:min, :max]
    #
    # @api public
    class ColorScale
      include MetadataRecord
      include PartKeywords

      value_attributes :thresholds, :colors
      value_lists :thresholds, :colors

      # Thresholds in the order of their colors.
      attr_reader :thresholds #: Array[Elements::ConditionalFormatThreshold]
      # Colors in the order of their thresholds.
      attr_reader :colors #: Array[Elements::Color]

      # @param thresholds [Array<Elements::ConditionalFormatThreshold, Hash>, nil] Thresholds, two or three.
      # @param colors [Array<Elements::Color, Hash, String, Symbol>, nil] Colors, one for each threshold.
      # @raise [ArgumentError] If +thresholds+ or +colors+ is not such an Array.
      #: (?thresholds: Array[untyped]?, ?colors: Array[untyped]?) -> void
      def initialize(thresholds: nil, colors: nil)
        raise ArgumentError, "colors must be an Array or nil (got #{colors.inspect})" unless colors.nil? || colors.is_a?(Array)

        @thresholds = MetadataRecord.list(ConditionalFormatThreshold, :thresholds, thresholds)
        @colors = (colors || EMPTY_ARRAY).map { |color| Color.normalize(color) }
        freeze
      end
    end

    # The data bar of a conditional format (<dataBar>).
    #
    # @example
    #   s.conditional_format("A1:A9", data_bar: { color: "5A8DD4" })
    #   bar = s.conditional_formats.last.data_bar
    #   bar.color.rgb   #=> "FF5A8DD4"
    #   bar.show_value? #=> true
    #
    # @api public
    class DataBar
      include MetadataRecord
      include PartKeywords

      value_attributes :thresholds, :color, :min_length, :max_length, :show_value
      value_lists :thresholds

      # Thresholds of the shortest and the longest bar.
      attr_reader :thresholds #: Array[Elements::ConditionalFormatThreshold]
      # Color of the bars, or nil when it was not given.
      attr_reader :color #: Elements::Color?
      # Length of the shortest bar in percent of the cell, or nil.
      attr_reader :min_length #: Integer?
      # Length of the longest bar in percent of the cell, or nil.
      attr_reader :max_length #: Integer?

      # @param thresholds [Array<Elements::ConditionalFormatThreshold, Hash>, nil] Two thresholds.
      # @param color [Elements::Color, Hash, String, Symbol, nil] Color of the bars.
      # @param min_length [Integer, nil] Length of the shortest bar in percent of the cell.
      # @param max_length [Integer, nil] Length of the longest bar in percent of the cell.
      # @param show_value [Boolean, nil] false to show the bars without the values of the cells.
      # @raise [ArgumentError] If +thresholds+ is not such an Array, or a value is not of its type.
      #: (?thresholds: Array[untyped]?, ?color: untyped, ?min_length: Integer?, ?max_length: Integer?, ?show_value: bool?) -> void
      def initialize(thresholds: nil, color: nil, min_length: nil, max_length: nil, show_value: nil)
        @thresholds = MetadataRecord.list(ConditionalFormatThreshold, :thresholds, thresholds)
        @color = Color.normalize(color)
        @min_length = min_length
        @max_length = max_length
        @show_value = show_value
        freeze
      end

      # Returns whether the cells show their values next to the bars (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_value?
        @show_value.nil? || @show_value ? true : false
      end
    end

    # The icon set of a conditional format (<iconSet>): an icon for each of its thresholds.
    #
    # @example
    #   s.conditional_format("A1:A9", icon_set: { icon_style: :three_arrows })
    #   icons = s.conditional_formats.last.icon_set
    #   icons.icon_style              #=> :three_arrows
    #   icons.thresholds.map(&:value) #=> ["0", "33", "67"]
    #
    # @api public
    class IconSet
      include MetadataRecord
      include PartKeywords

      value_attributes :icon_style, :thresholds, :reverse, :percent, :show_value
      value_lists :thresholds

      # Icons, such as +:three_arrows+. A name that is not in the schema is kept as the String a file gave.
      attr_reader :icon_style #: (Symbol | String)?
      # Thresholds, one for each icon.
      attr_reader :thresholds #: Array[Elements::ConditionalFormatThreshold]

      # @param icon_style [Symbol, String, nil] Icons, by the names that {#icon_style} has.
      # @param thresholds [Array<Elements::ConditionalFormatThreshold, Hash>, nil] Thresholds, one for each icon.
      # @param reverse [Boolean, nil] Whether the icons are in the reverse order.
      # @param percent [Boolean, nil] Whether the thresholds are percentages.
      # @param show_value [Boolean, nil] false to show the icons without the values of the cells.
      # @raise [ArgumentError] If +thresholds+ is not such an Array, or a value is not of its type.
      #: (?icon_style: (Symbol | String)?, ?thresholds: Array[untyped]?, ?reverse: bool?, ?percent: bool?, ?show_value: bool?) -> void
      def initialize(icon_style: nil, thresholds: nil, reverse: nil, percent: nil, show_value: nil)
        @icon_style = Enums.from_xml(:cf_icon_set, icon_style)
        @thresholds = MetadataRecord.list(ConditionalFormatThreshold, :thresholds, thresholds)
        @reverse = reverse
        @percent = percent
        @show_value = show_value
        freeze
      end

      # Returns whether the icons are in the reverse order.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def reverse?
        @reverse ? true : false
      end

      # Returns whether the thresholds are percentages (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def percent?
        @percent.nil? || @percent ? true : false
      end

      # Returns whether the cells show their values next to the icons (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_value?
        @show_value.nil? || @show_value ? true : false
      end
    end

    # Conditional format definition (<conditionalFormatting> and <cfRule>).
    #
    # @example Repeat a rule of a loaded workbook in another one
    #   rule = Elements::ConditionalFormat.new(sqref: "A1:A9", type: :cell_is, operator: :greater_than, formulas: ["10"])
    #   s.conditional_format(**rule.to_h)
    #   s.conditional_formats.last == rule #=> true
    #
    # @api public
    class ConditionalFormat
      include MetadataRecord

      OPTIONS_OF = :conditional_format
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        rules: "conditional formats are flat; pass rule attributes directly",
        dxf_id: "use :differential_format_id",
        format_id: "use :differential_format_id",
        std_dev: "use :standard_deviation",
        formula: "use :formulas",
        colors: "use color_scale: { colors: }",
        color: "use data_bar: { color: }",
        icon_style: "use icon_set: { icon_style: }"
      }.freeze
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :sqref, :type, :differential_format_id, :priority, :operator, :formulas, :text, :time_period,
        :rank, :standard_deviation, :above_average, :equal_average, :bottom, :percent,
        :stop_if_true, :color_scale, :data_bar, :icon_set, :pivot,
        :options,
        open_keywords: true
      )
      value_lists :formulas

      FORMULA_ATTRIBUTES = %i[formulas].freeze
      private_constant :FORMULA_ATTRIBUTES

      # Target cell or range sequence reference.
      attr_reader :sqref #: String?
      # Rule type.
      attr_reader :type #: (Symbol | String)?
      # Rule evaluation priority.
      attr_reader :priority #: Integer?
      # Comparison operator.
      attr_reader :operator #: (Symbol | String)?
      # Rule formula expressions.
      attr_reader :formulas #: Array[String]
      # Target text substring.
      attr_reader :text #: String?
      # Date time period.
      attr_reader :time_period #: (Symbol | String)?
      # Top/bottom N rank value.
      attr_reader :rank #: Integer?
      # Color scale of a +:color_scale+ rule, or nil.
      attr_reader :color_scale #: Elements::ColorScale?
      # Data bar of a +:data_bar+ rule, or nil.
      attr_reader :data_bar #: Elements::DataBar?
      # Icon set of an +:icon_set+ rule, or nil.
      attr_reader :icon_set #: Elements::IconSet?

      #: (?sqref: String?, ?type: (Symbol | String)?, ?differential_format_id: Integer?, ?priority: Integer?, ?operator: (Symbol | String)?, ?formulas: (Array[untyped] | String | Numeric)?, ?text: String?, ?time_period: (Symbol | String)?, ?rank: Integer?, ?standard_deviation: Integer?, ?above_average: bool?, ?equal_average: bool?, ?bottom: bool?, ?percent: bool?, ?stop_if_true: bool?, ?color_scale: (Elements::ColorScale | Hash[Symbol, untyped])?, ?data_bar: (Elements::DataBar | Hash[Symbol, untyped])?, ?icon_set: (Elements::IconSet | Hash[Symbol, untyped])?, ?pivot: bool?, **untyped) -> void
      def initialize(sqref: nil, type: nil, differential_format_id: nil, priority: nil, operator: nil, formulas: nil, text: nil, time_period: nil, rank: nil, standard_deviation: nil, above_average: nil, equal_average: nil, bottom: nil, percent: nil, stop_if_true: nil, color_scale: nil, data_bar: nil, icon_set: nil, pivot: nil, **opts)
        @sqref = sqref
        @type = Enums.from_xml(:cf_type, type)
        @differential_format_id = differential_format_id
        @priority = priority
        @operator = Enums.from_xml(:cf_operator, operator)
        @formulas = Array(formulas).map(&:to_s).freeze
        @text = text
        @time_period = Enums.from_xml(:cf_time_period, time_period)
        @rank = rank
        @standard_deviation = standard_deviation
        @above_average = above_average
        @equal_average = equal_average
        @bottom = bottom
        @percent = percent
        @stop_if_true = stop_if_true
        @color_scale = MetadataRecord.part(ColorScale, :color_scale, color_scale)
        @data_bar = MetadataRecord.part(DataBar, :data_bar, data_bar)
        @icon_set = MetadataRecord.part(IconSet, :icon_set, icon_set)
        @pivot = pivot
        DslHelpers.reject_unknown_keywords(ConditionalFormat, opts, DslHelpers::CONDITIONAL_FORMAT_KEYS) unless opts.empty?
        @options = (opts unless opts.empty?)
        freeze
      end

      # Returns the index of the differential format of the rule (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      attr_reader :differential_format_id #: Integer?

      # Returns the number of standard deviations from the mean that an :above_average rule takes (`stdDev`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      attr_reader :standard_deviation #: Integer?

      # Returns whether rule matches above average values (ECMA-376 default: true for :above_average rules).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def above_average?
        return @above_average ? true : false unless @type == :above_average

        @above_average.nil? || @above_average ? true : false
      end

      # Returns whether rule matches equal average values.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def equal_average?
        @equal_average ? true : false
      end

      # Returns whether rule matches bottom values.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bottom?
        @bottom ? true : false
      end

      # Returns whether rank is evaluated as a percentage.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def percent?
        @percent ? true : false
      end

      # Returns whether formatting evaluation stops if rule is true.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def stop_if_true?
        @stop_if_true ? true : false
      end

      # Returns whether conditional format applies to pivot table.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot?
        @pivot ? true : false
      end
    end
  end
end
