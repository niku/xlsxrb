# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # One condition of a sort state (<sortCondition>): a range and the way to order it.
    #
    # @example
    #   condition = Elements::SortCondition.new(ref: "B2:B10", descending: true)
    #   condition.descending? #=> true
    #
    # @api public
    class SortCondition
      include MetadataRecord

      REMOVED_KEYWORDS = { dxf_id: "use :differential_format_id" }.freeze # :nodoc:

      value_attributes :ref, :descending, :sort_by, :custom_list, :differential_format_id, :icon_set, :icon_id

      # Range that the condition orders.
      attr_reader :ref #: String?
      # What the condition orders by (`sortBy`: "value", "cellColor", "fontColor", or "icon"), or nil.
      attr_reader :sort_by #: String?
      # Custom list that gives the order (`customList`), or nil.
      attr_reader :custom_list #: String?
      # Icon set to order by (`:three_arrows`, etc.), or nil.
      attr_reader :icon_set #: (Symbol | String)?
      # Index of the icon in the icon set (`iconId`), or nil.
      attr_reader :icon_id #: Integer?

      # @param ref [String, nil] Range that the condition orders.
      # @param descending [Boolean, nil] Whether the order is descending.
      # @param sort_by [Symbol, String, nil] What the condition orders by: :value, :cell_color, :font_color, or :icon. It is held as its OOXML name.
      # @param custom_list [String, nil] Custom list that gives the order.
      # @param differential_format_id [Integer, nil] Index of the differential format to order by.
      # @param icon_set [Symbol, String, nil] Icon set to order by; an OOXML name such as "3Arrows" becomes its Symbol.
      # @param icon_id [Integer, nil] Index of the icon in the icon set.
      #
      #: (?ref: String?, ?descending: bool?, ?sort_by: (String | Symbol)?, ?custom_list: String?, ?differential_format_id: Integer?, ?icon_set: (Symbol | String)?, ?icon_id: Integer?) -> void
      def initialize(ref: nil, descending: nil, sort_by: nil, custom_list: nil, differential_format_id: nil, icon_set: nil, icon_id: nil)
        @ref = ref
        @descending = descending
        @sort_by = sort_by.is_a?(Symbol) ? Enums.to_xml(:sort_by, sort_by) : sort_by
        @custom_list = custom_list
        @differential_format_id = differential_format_id
        @icon_set = Enums.from_xml(:cf_icon_set, icon_set)
        @icon_id = icon_id
        freeze
      end

      # Returns the index of the differential format to order by (`dxfId`), or nil.
      attr_reader :differential_format_id #: Integer?

      # Returns whether the order is descending.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def descending?
        @descending ? true : false
      end
    end

    # Sort state configuration (<sortState>).
    # @api public
    class SortState
      include MetadataRecord

      value_attributes :ref, :column_sort, :case_sensitive, :sort_method, :conditions

      REMOVED_KEYWORDS = { sort_conditions: "use :conditions" }.freeze

      # Sorted range reference.
      attr_reader :ref #: String?
      # Sort method (:pin_yin, :stroke, or :none).
      attr_reader :sort_method #: (Symbol | String)?
      # Sort conditions, in the order they apply.
      attr_reader :conditions #: Array[Elements::SortCondition]?

      # @param ref [String, nil] Sorted range reference.
      # @param column_sort [Boolean, nil] Whether the sort orders columns, not rows.
      # @param case_sensitive [Boolean, nil] Whether sorting is case sensitive.
      # @param sort_method [Symbol, String, nil] Sort method.
      # @param conditions [Array<Elements::SortCondition, Hash>, nil] Sort conditions: each an
      #   {Elements::SortCondition}, or a Hash of its keywords (+{ ref: "B2:B10", descending: true }+).
      # @raise [ArgumentError] If +conditions+ is not an Array of these, or a Hash has an unknown key.
      #: (?ref: String?, ?column_sort: bool?, ?case_sensitive: bool?, ?sort_method: (Symbol | String)?, ?conditions: Array[Elements::SortCondition | Hash[Symbol, untyped]]?) -> void
      def initialize(ref: nil, column_sort: nil, case_sensitive: nil, sort_method: nil, conditions: nil)
        @ref = ref
        @column_sort = column_sort
        @case_sensitive = case_sensitive
        @sort_method = Enums.from_xml(:sort_method, sort_method)
        @conditions = MetadataRecord.parts(SortCondition, :conditions, conditions)
        freeze
      end

      # Returns whether the sort orders columns, not rows.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def column_sort?
        @column_sort ? true : false
      end

      # Returns whether sorting is case sensitive.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def case_sensitive?
        @case_sensitive ? true : false
      end
    end

    # AutoFilter column configuration (<filterColumn>).
    # @api public
    class FilterColumn
      include MetadataRecord

      value_attributes :column_id, :filters, :custom_filters, :dynamic_filter, :top10, :color_filter, :icon_filter, :hidden_button, :show_button, :blank, :custom_filters_and, :calendar_type, :date_group_items

      # 0-based column index within the autoFilter range.
      attr_reader :column_id #: Integer?
      # Discrete filter values.
      attr_reader :filters #: Array[untyped]?
      # Custom filter condition entries.
      attr_reader :custom_filters #: Array[untyped]?
      # Dynamic date filter specification.
      attr_reader :dynamic_filter #: Hash[Symbol, untyped]?
      # Top/bottom N filter specification.
      attr_reader :top10 #: Hash[Symbol, untyped]?
      # Color filter specification.
      attr_reader :color_filter #: Hash[Symbol, untyped]?
      # Icon filter specification.
      attr_reader :icon_filter #: Hash[Symbol, untyped]?
      # Calendar of the discrete filter values and date groups (calendarType of <filters>), such as "gregorian".
      attr_reader :calendar_type #: (String | Symbol)?
      # Date groups of a discrete filter (<dateGroupItem>): Hashes with :date_time_grouping and,
      # down to that grouping, :year, :month, :day, :hour, :minute, and :second.
      attr_reader :date_group_items #: Array[Hash[Symbol, untyped]]?

      #: (?column_id: Integer?, ?filters: Array[untyped]?, ?custom_filters: Array[untyped]?, ?dynamic_filter: Hash[Symbol, untyped]?, ?top10: Hash[Symbol, untyped]?, ?color_filter: Hash[Symbol, untyped]?, ?icon_filter: Hash[Symbol, untyped]?, ?hidden_button: bool?, ?show_button: bool?, ?blank: bool?, ?custom_filters_and: bool?, ?calendar_type: (String | Symbol)?, ?date_group_items: Array[Hash[Symbol, untyped]]?) -> void
      def initialize(column_id: nil, filters: nil, custom_filters: nil, dynamic_filter: nil, top10: nil, color_filter: nil, icon_filter: nil, hidden_button: false, show_button: true, blank: nil, custom_filters_and: nil, calendar_type: nil, date_group_items: nil)
        DslHelpers.reject_filter_names({ custom_filters: custom_filters, dynamic_filter: dynamic_filter, top10: top10, color_filter: color_filter })
        @column_id = column_id
        @filters = filters
        @custom_filters = custom_filters
        @dynamic_filter = dynamic_filter
        @top10 = top10
        @color_filter = color_filter
        @icon_filter = icon_filter
        @hidden_button = hidden_button || false
        @show_button = show_button.nil? || show_button ? true : false
        @blank = blank
        @custom_filters_and = custom_filters_and
        @calendar_type = calendar_type
        @date_group_items = date_group_items
        freeze
      end

      # Returns the criteria of a filter by the index of their column, each as a FilterColumn.
      # @api private
      #: (Hash[untyped, untyped] columns) -> Hash[Integer, Elements::FilterColumn]
      def self.by_index(columns)
        columns.to_h do |key, value|
          index = key.to_i
          column = case value
                   when FilterColumn then value
                   when Hash then from_spec(index, value)
                   when Array then new(column_id: index, filters: value)
                   else new(column_id: index, filters: [value.to_s])
                   end
          [index, column]
        end
      end

      # Returns whether the AutoFilter button for this column is hidden.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden_button?
        @hidden_button ? true : false
      end

      # Returns whether the filter dropdown button is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_button?
        @show_button ? true : false
      end

      # Returns whether blank cells match the filter.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def blank?
        @blank ? true : false
      end

      # Returns whether both conditions of a custom filter have to match, and not one of them.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_filters_and?
        @custom_filters_and ? true : false
      end

      # Builds a FilterColumn from the filter Hash that the reader and Worksheet#filter_column
      # use: { type: :filters, values: [...], calendar_type:, date_group_items: [...] },
      # { type: :custom, operator:, value: } or
      # { type: :custom, filters: [...] }, { type: :dynamic, ... }, { type: :top10, ... },
      # { type: :color_filter, ... }, or { type: :icon_filter, ... }. A Hash with member
      # keys and no :type is passed to new as is.
      #
      # @param column_id [Integer] 0-based column within the filter range.
      # @param spec [Hash]
      # @return [FilterColumn]
      # @raise [ArgumentError] for an unknown :type.
      # @api private
      #: (Integer column_id, Hash[Symbol, untyped] spec) -> FilterColumn
      def self.from_spec(column_id, spec)
        type = spec[:type]
        return new(column_id: column_id, **spec.except(:column_id)) if type.nil?

        DslHelpers.reject_filter_names(spec)
        base = { column_id: column_id, hidden_button: spec[:hidden_button], show_button: spec[:show_button] }
        detail = spec.except(:type, :hidden_button, :show_button)
        case type.to_sym
        when :filters then new(**base, filters: Array(detail[:values]), blank: detail[:blank], calendar_type: detail[:calendar_type], date_group_items: detail[:date_group_items])
        when :custom then new(**base, custom_filters: detail[:filters] || [{ operator: detail[:operator], value: detail[:value] }], custom_filters_and: detail[:and])
        when :dynamic then new(**base, dynamic_filter: detail)
        when :top10 then new(**base, top10: detail)
        when :color_filter then new(**base, color_filter: detail)
        when :icon_filter then new(**base, icon_filter: detail)
        else raise ArgumentError, "unknown filter type: #{type.inspect}"
        end
      end

      # Returns the filter Hash that the worksheet writer emits (see .from_spec).
      #
      # @return [Hash{Symbol => Object}]
      # @api private
      #: () -> Hash[Symbol, untyped]
      def to_spec
        spec = if (filters && !filters.empty?) || @blank || calendar_type || (date_group_items && !date_group_items.empty?)
                 { type: :filters, values: filters || [], blank: @blank, calendar_type: calendar_type, date_group_items: date_group_items }.compact
               elsif custom_filters && custom_filters.size == 1 then { type: :custom, operator: custom_filters.first[:operator], value: custom_filters.first[:value] }
               elsif custom_filters && !custom_filters.empty? then { type: :custom, filters: custom_filters, and: @custom_filters_and }.compact
               elsif dynamic_filter then { type: :dynamic, **dynamic_filter }
               elsif top10 then { type: :top10, **top10 }
               elsif color_filter then { type: :color_filter, **color_filter }
               elsif icon_filter then { type: :icon_filter, **icon_filter }
               else {}
               end
        spec[:hidden_button] = true if hidden_button?
        spec[:show_button] = false unless show_button?
        spec
      end
    end
  end
end
