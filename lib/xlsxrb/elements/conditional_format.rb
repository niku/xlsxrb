# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Conditional format definition (<conditionalFormatting> and <cfRule>).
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

      value_attributes(
        :sqref, :type, :differential_format_id, :priority, :operator, :formulas, :text, :time_period,
        :rank, :standard_deviation, :above_average, :equal_average, :bottom, :percent,
        :stop_if_true, :color_scale, :data_bar, :icon_set, :pivot,
        :options,
        open_keywords: true
      )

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
      attr_reader :formulas #: Array[String]?
      # Target text substring.
      attr_reader :text #: String?
      # Date time period.
      attr_reader :time_period #: (Symbol | String)?
      # Top/bottom N rank value.
      attr_reader :rank #: Integer?
      # Color scale definition hash. Its +thresholds+ (+cfvo+ in the file) each have +type+, +value+, and +greater_than_or_equal+.
      attr_reader :color_scale #: Hash[Symbol, untyped]?
      # Data bar definition hash. Its thresholds are held as those of a color scale.
      attr_reader :data_bar #: Hash[Symbol, untyped]?
      # Icon set definition hash. Its thresholds are held as those of a color scale.
      attr_reader :icon_set #: Hash[Symbol, untyped]?

      # Normalizes the options of a color scale, data bar, or icon set into a frozen copy.
      #
      # @api private
      #: (untyped options) -> untyped
      def self.normalize_rule_options(options)
        case options
        when Hash
          options.to_h { |key, value| [key, normalize_rule_option(key, value)] }.freeze
        else options
        end
      end

      # Normalizes one option of a rule: the thresholds, colors, and the icon set name.
      #
      # @api private
      #: (untyped key, untyped value) -> untyped
      def self.normalize_rule_option(key, value)
        case key
        when :thresholds then normalize_thresholds(value)
        when :colors then normalize_colors(value)
        when :color then Color.normalize(value)
        when :icon_style then Enums.from_xml(:cf_icon_set, value)
        else value
        end
      end

      # @api private
      #: (untyped colors) -> untyped
      def self.normalize_colors(colors)
        case colors
        when Array then colors.map { |color| Color.normalize(color) }.freeze
        else colors
        end
      end

      # Normalizes an array of the Hashes of thresholds by converting +type+ through {Enums} and +value+ to String.
      #
      # @api private
      #: (untyped thresholds) -> untyped
      def self.normalize_thresholds(thresholds)
        case thresholds
        when Array then thresholds.map { |threshold| normalize_threshold(threshold) }.freeze
        else thresholds
        end
      end

      # @api private
      #: (untyped threshold) -> untyped
      def self.normalize_threshold(threshold)
        case threshold
        when Hash
          threshold.to_h do |key, value|
            case key
            when :type then [key, Enums.from_xml(:cfvo_type, value)]
            when :value then [key, value&.to_s]
            else [key, value]
            end
          end.freeze
        else
          threshold
        end
      end

      #: (?sqref: String?, ?type: (Symbol | String)?, ?differential_format_id: Integer?, ?priority: Integer?, ?operator: (Symbol | String)?, ?formulas: (Array[untyped] | String | Numeric)?, ?text: String?, ?time_period: (Symbol | String)?, ?rank: Integer?, ?standard_deviation: Integer?, ?above_average: bool?, ?equal_average: bool?, ?bottom: bool?, ?percent: bool?, ?stop_if_true: bool?, ?color_scale: Hash[Symbol, untyped]?, ?data_bar: Hash[Symbol, untyped]?, ?icon_set: Hash[Symbol, untyped]?, ?pivot: bool?, **untyped) -> void
      def initialize(sqref: nil, type: nil, differential_format_id: nil, priority: nil, operator: nil, formulas: nil, text: nil, time_period: nil, rank: nil, standard_deviation: nil, above_average: nil, equal_average: nil, bottom: nil, percent: nil, stop_if_true: nil, color_scale: nil, data_bar: nil, icon_set: nil, pivot: nil, **opts)
        @sqref = sqref
        @type = Enums.from_xml(:cf_type, type)
        @differential_format_id = differential_format_id
        @priority = priority
        @operator = Enums.from_xml(:cf_operator, operator)
        @formulas = (Array(formulas).map(&:to_s).freeze unless formulas.nil?)
        @text = text
        @time_period = Enums.from_xml(:cf_time_period, time_period)
        @rank = rank
        @standard_deviation = standard_deviation
        @above_average = above_average
        @equal_average = equal_average
        @bottom = bottom
        @percent = percent
        @stop_if_true = stop_if_true
        @color_scale = self.class.normalize_rule_options(color_scale)
        @data_bar = self.class.normalize_rule_options(data_bar)
        @icon_set = self.class.normalize_rule_options(icon_set)
        @pivot = pivot
        @options = (opts unless opts.empty?)
        freeze
      end

      # Returns the index of the differential format of the rule (`dxfId`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      attr_reader :differential_format_id

      # Returns the number of standard deviations from the mean that an :above_average rule takes (`stdDev`), or nil.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      attr_reader :standard_deviation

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
