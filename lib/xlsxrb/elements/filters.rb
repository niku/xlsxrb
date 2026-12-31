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
      # What the condition orders by (`sortBy`: :value, :cell_color, :font_color, or :icon), or nil.
      attr_reader :sort_by #: (Symbol | String)?
      # Custom list that gives the order (`customList`), or nil.
      attr_reader :custom_list #: String?
      # Icon set to order by (`:three_arrows`, etc.), or nil.
      attr_reader :icon_set #: (Symbol | String)?
      # Index of the icon in the icon set (`iconId`), or nil.
      attr_reader :icon_id #: Integer?

      # @param ref [String, nil] Range that the condition orders.
      # @param descending [Boolean, nil] Whether the order is descending.
      # @param sort_by [Symbol, String, nil] What the condition orders by: :value, :cell_color, :font_color, or :icon; an OOXML name such as "cellColor" becomes its Symbol.
      # @param custom_list [String, nil] Custom list that gives the order.
      # @param differential_format_id [Integer, nil] Index of the differential format to order by.
      # @param icon_set [Symbol, String, nil] Icon set to order by; an OOXML name such as "3Arrows" becomes its Symbol.
      # @param icon_id [Integer, nil] Index of the icon in the icon set.
      #
      #: (?ref: String?, ?descending: bool?, ?sort_by: (Symbol | String)?, ?custom_list: String?, ?differential_format_id: Integer?, ?icon_set: (Symbol | String)?, ?icon_id: Integer?) -> void
      def initialize(ref: nil, descending: nil, sort_by: nil, custom_list: nil, differential_format_id: nil, icon_set: nil, icon_id: nil)
        @ref = ref
        @descending = descending
        @sort_by = Enums.from_xml(:sort_by, sort_by)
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

    # The filter of the largest or smallest values of a column (<top10>).
    #
    # @example
    #   filter = Elements::Top10Filter.new(value: 5, top: false)
    #   filter.top?     #=> false
    #   filter.percent? #=> false
    #
    # @api public
    class Top10Filter
      include MetadataRecord
      include PartKeywords

      REMOVED_KEYWORDS = { val: "use :value", filter_val: "use :filter_value" }.freeze # :nodoc:

      value_attributes :top, :percent, :value, :filter_value

      # How many values are shown, or how many percent of them.
      attr_reader :value #: Numeric?
      # The value of the last cell that is shown, as the application that filtered the rows wrote it, or nil.
      attr_reader :filter_value #: Numeric?

      # @param top [Boolean, nil] false for the smallest values.
      # @param percent [Boolean, nil] Whether +value+ is a percentage of the rows.
      # @param value [Numeric, nil] How many values are shown.
      # @param filter_value [Numeric, nil] The value of the last cell that is shown.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?top: bool?, ?percent: bool?, ?value: Numeric?, ?filter_value: Numeric?) -> void
      def initialize(top: nil, percent: nil, value: nil, filter_value: nil)
        @top = top
        @percent = percent
        @value = value
        @filter_value = filter_value
        freeze
      end

      # Returns whether the largest values are shown, and not the smallest ones (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def top?
        @top.nil? || @top ? true : false
      end

      # Returns whether the value is a percentage of the rows.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def percent?
        @percent ? true : false
      end
    end

    # A filter whose values follow the date of today or the cells of the column (<dynamicFilter>).
    #
    # @example
    #   filter = Elements::DynamicFilter.new(type: :above_average, value: 12.5)
    #   filter.type #=> :above_average
    #
    # @api public
    class DynamicFilter
      include MetadataRecord
      include PartKeywords

      REMOVED_KEYWORDS = { val: "use :value", val_iso: "use :value_iso", max_val: "use :max_value", max_val_iso: "use :max_value_iso" }.freeze # :nodoc:

      value_attributes :type, :value, :value_iso, :max_value, :max_value_iso

      # What the filter shows, such as +:above_average+ or +:this_month+. {WorksheetBuilder#filter_column} takes it as
      # +dynamic_type:+ next to +type: :dynamic+. A name that is not in the schema is kept as the String a file gave.
      attr_reader :type #: (Symbol | String)?
      # The value that the filter compares with, or the first one of a period, as the application computed it, or nil.
      attr_reader :value #: Numeric?
      # The first date of a period as text, or nil.
      attr_reader :value_iso #: String?
      # The end of a period, or nil.
      attr_reader :max_value #: Numeric?
      # The end of a period as text, or nil.
      attr_reader :max_value_iso #: String?

      # @param type [Symbol, String, nil] What the filter shows; an OOXML name such as "aboveAverage" becomes its Symbol.
      # @param value [Numeric, nil] The value that the filter compares with, or the first one of a period.
      # @param value_iso [String, nil] The first date of a period as text.
      # @param max_value [Numeric, nil] The end of a period.
      # @param max_value_iso [String, nil] The end of a period as text.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?type: (Symbol | String)?, ?value: Numeric?, ?value_iso: String?, ?max_value: Numeric?, ?max_value_iso: String?) -> void
      def initialize(type: nil, value: nil, value_iso: nil, max_value: nil, max_value_iso: nil)
        @type = Enums.from_xml(:dynamic_filter_type, type)
        @value = value
        @value_iso = value_iso
        @max_value = max_value
        @max_value_iso = max_value_iso
        freeze
      end
    end

    # The filter of the cells with the color of a differential format (<colorFilter>).
    #
    # @example
    #   Elements::ColorFilter.new(differential_format_id: 0).cell_color? #=> true
    #
    # @api public
    class ColorFilter
      include MetadataRecord
      include PartKeywords

      REMOVED_KEYWORDS = { dxf_id: "use :differential_format_id" }.freeze # :nodoc:

      value_attributes :differential_format_id, :cell_color

      # Index of the differential format that holds the color, or nil.
      attr_reader :differential_format_id #: Integer?

      # @param differential_format_id [Integer, nil] Index of the differential format that holds the color.
      # @param cell_color [Boolean, nil] false to compare the color of the text, and not that of the cell.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?differential_format_id: Integer?, ?cell_color: bool?) -> void
      def initialize(differential_format_id: nil, cell_color: nil)
        @differential_format_id = differential_format_id
        @cell_color = cell_color
        freeze
      end

      # Returns whether the color of the cell is compared, and not that of its text (ECMA-376 default: true).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def cell_color?
        @cell_color.nil? || @cell_color ? true : false
      end
    end

    # The filter of the cells that show an icon of a conditional format (<iconFilter>).
    #
    # @example
    #   filter = Elements::IconFilter.new(icon_set: :three_arrows, icon_id: 2)
    #   filter.icon_set #=> :three_arrows
    #
    # @api public
    class IconFilter
      include MetadataRecord
      include PartKeywords

      value_attributes :icon_set, :icon_id

      # Icon set that has the icon, such as +:three_arrows+. A name that is not in the schema is kept as the String a file gave.
      attr_reader :icon_set #: (Symbol | String)?
      # Index of the icon in the icon set, or nil for the cells without an icon.
      attr_reader :icon_id #: Integer?

      # @param icon_set [Symbol, String, nil] Icon set that has the icon; an OOXML name such as "3Arrows" becomes its Symbol.
      # @param icon_id [Integer, nil] Index of the icon in the icon set.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?icon_set: (Symbol | String)?, ?icon_id: Integer?) -> void
      def initialize(icon_set: nil, icon_id: nil)
        @icon_set = Enums.from_xml(:cf_icon_set, icon_set)
        @icon_id = icon_id
        freeze
      end
    end

    # One condition of a filter (<customFilter>).
    #
    # @example
    #   condition = Elements::CustomFilter.new(operator: :greater_than, value: 5)
    #   condition.value #=> "5"
    #
    # @api public
    class CustomFilter
      include MetadataRecord
      include PartKeywords

      REMOVED_KEYWORDS = { val: "use :value" }.freeze # :nodoc:

      value_attributes :operator, :value

      # How the cells are compared, such as +:greater_than+, or nil, which means +:equal+. A name that is not in the
      # schema is kept as the String a file gave.
      attr_reader :operator #: (Symbol | String)?
      # The value that the cells are compared with, as text.
      attr_reader :value #: String?

      # @param operator [Symbol, String, nil] How the cells are compared; an OOXML name such as "greaterThan" becomes its Symbol.
      # @param value [String, Numeric, Boolean, nil] The value that the cells are compared with; kept as a String.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?operator: (Symbol | String)?, ?value: untyped) -> void
      def initialize(operator: nil, value: nil)
        @operator = Enums.from_xml(:filter_operator, operator)
        @value = value&.to_s
        freeze
      end
    end

    # A period whose dates a filter shows (<dateGroupItem>).
    #
    # @example The dates of March 2026
    #   Elements::DateGroupItem.new(date_time_grouping: :month, year: 2026, month: 3)
    #
    # @api public
    class DateGroupItem
      include MetadataRecord
      include PartKeywords

      value_attributes :date_time_grouping, :year, :month, :day, :hour, :minute, :second

      # The length of the period: +:year+, +:month+, +:day+, +:hour+, +:minute+, or +:second+. A name that is not in the
      # schema is kept as the String a file gave.
      attr_reader :date_time_grouping #: (Symbol | String)?
      # Year of the period.
      attr_reader :year #: Integer?
      # Month of the period, or nil for a year.
      attr_reader :month #: Integer?
      # Day of the period, or nil for a longer one.
      attr_reader :day #: Integer?
      # Hour of the period, or nil for a longer one.
      attr_reader :hour #: Integer?
      # Minute of the period, or nil for a longer one.
      attr_reader :minute #: Integer?
      # Second of the period, or nil for a longer one.
      attr_reader :second #: Integer?

      # @param date_time_grouping [Symbol, String, nil] The length of the period.
      # @param year [Integer, nil] Year of the period.
      # @param month [Integer, nil] Month of the period.
      # @param day [Integer, nil] Day of the period.
      # @param hour [Integer, nil] Hour of the period.
      # @param minute [Integer, nil] Minute of the period.
      # @param second [Integer, nil] Second of the period.
      # @raise [ArgumentError] If a value is not of its type.
      #: (?date_time_grouping: (Symbol | String)?, ?year: Integer?, ?month: Integer?, ?day: Integer?, ?hour: Integer?, ?minute: Integer?, ?second: Integer?) -> void
      def initialize(date_time_grouping: nil, year: nil, month: nil, day: nil, hour: nil, minute: nil, second: nil)
        @date_time_grouping = Enums.from_xml(:date_time_grouping, date_time_grouping)
        @year = year
        @month = month
        @day = day
        @hour = hour
        @minute = minute
        @second = second
        freeze
      end
    end

    # AutoFilter column configuration (<filterColumn>).
    # @api public
    class FilterColumn
      include MetadataRecord

      value_attributes :column_id, :filters, :custom_filters, :dynamic_filter, :top10, :color_filter, :icon_filter, :hidden_button, :show_button, :blank, :custom_filters_and, :calendar_type, :date_group_items

      # 0-based column index within the autoFilter range.
      attr_reader :column_id #: Integer?
      # Texts of the cells that are shown, or nil.
      attr_reader :filters #: Array[String]?
      # Conditions that the cells are compared with, one or two, or nil.
      attr_reader :custom_filters #: Array[Elements::CustomFilter]?
      # Filter that follows the date of today or the cells of the column, or nil.
      attr_reader :dynamic_filter #: Elements::DynamicFilter?
      # Filter of the largest or smallest values, or nil.
      attr_reader :top10 #: Elements::Top10Filter?
      # Filter by a color, or nil.
      attr_reader :color_filter #: Elements::ColorFilter?
      # Filter by an icon, or nil.
      attr_reader :icon_filter #: Elements::IconFilter?
      # Calendar of the texts and the periods, such as +:gregorian+. A name that is not in the schema is kept as the String a file gave.
      attr_reader :calendar_type #: (Symbol | String)?
      # Periods whose dates are shown, or nil.
      attr_reader :date_group_items #: Array[Elements::DateGroupItem]?

      # @param column_id [Integer, nil] 0-based index of the column in the range of the filter.
      # @param filters [Array<String, Numeric, Boolean>, nil] Texts of the cells that are shown; kept as Strings.
      # @param custom_filters [Array<Elements::CustomFilter, Hash>, nil] Conditions that the cells are compared with.
      # @param dynamic_filter [Elements::DynamicFilter, Hash, nil] Filter that follows the date of today or the cells of the
      #   column. A Hash takes its type as +dynamic_type:+ too, as {WorksheetBuilder#filter_column} does.
      # @param top10 [Elements::Top10Filter, Hash, nil] Filter of the largest or smallest values.
      # @param color_filter [Elements::ColorFilter, Hash, nil] Filter by a color.
      # @param icon_filter [Elements::IconFilter, Hash, nil] Filter by an icon.
      # @param hidden_button [Boolean, nil] Whether the button of the filter is hidden.
      # @param show_button [Boolean, nil] Whether the button of the filter is shown.
      # @param blank [Boolean, nil] Whether empty cells are shown.
      # @param custom_filters_and [Boolean, nil] Whether both conditions have to match.
      # @param calendar_type [Symbol, String, nil] Calendar of the texts and the periods.
      # @param date_group_items [Array<Elements::DateGroupItem, Hash>, nil] Periods whose dates are shown.
      # @raise [ArgumentError] If a part is of another kind, or a Hash has an unknown key.
      # @rbs %a{rbs:test:skip}
      #: (?column_id: Integer?, ?filters: Array[untyped]?, ?custom_filters: Array[Elements::CustomFilter | Hash[Symbol, untyped]]?, ?dynamic_filter: (Elements::DynamicFilter | Hash[Symbol, untyped])?, ?top10: (Elements::Top10Filter | Hash[Symbol, untyped])?, ?color_filter: (Elements::ColorFilter | Hash[Symbol, untyped])?, ?icon_filter: (Elements::IconFilter | Hash[Symbol, untyped])?, ?hidden_button: bool?, ?show_button: bool?, ?blank: bool?, ?custom_filters_and: bool?, ?calendar_type: (String | Symbol)?, ?date_group_items: Array[Elements::DateGroupItem | Hash[Symbol, untyped]]?) -> void
      def initialize(column_id: nil, filters: nil, custom_filters: nil, dynamic_filter: nil, top10: nil, color_filter: nil, icon_filter: nil, hidden_button: false, show_button: true, blank: nil, custom_filters_and: nil, calendar_type: nil, date_group_items: nil)
        DslHelpers.reject_filter_names({ custom_filters: custom_filters, dynamic_filter: dynamic_filter, top10: top10, color_filter: color_filter })
        raise ArgumentError, "filters must be an Array or nil (got #{filters.inspect})" unless filters.nil? || filters.is_a?(Array)

        @column_id = column_id
        @filters = filters&.map(&:to_s)
        @custom_filters = MetadataRecord.parts(CustomFilter, :custom_filters, custom_filters)
        dynamic_filter = { type: dynamic_filter[:dynamic_type], **dynamic_filter.except(:dynamic_type) } if dynamic_filter.is_a?(Hash) && dynamic_filter.key?(:dynamic_type)
        @dynamic_filter = MetadataRecord.part(DynamicFilter, :dynamic_filter, dynamic_filter)
        @top10 = MetadataRecord.part(Top10Filter, :top10, top10)
        @color_filter = MetadataRecord.part(ColorFilter, :color_filter, color_filter)
        @icon_filter = MetadataRecord.part(IconFilter, :icon_filter, icon_filter)
        @hidden_button = hidden_button || false
        @show_button = show_button.nil? || show_button ? true : false
        @blank = blank
        @custom_filters_and = custom_filters_and
        @calendar_type = Enums.from_xml(:calendar_type, calendar_type)
        @date_group_items = MetadataRecord.parts(DateGroupItem, :date_group_items, date_group_items)
        freeze
        DslHelpers.warn_filter_kinds(self, "Elements::FilterColumn") unless Deprecation.called_from_library?(through: "new")
      end

      # The attributes that hold criteria.
      CRITERIA = %i[filters custom_filters dynamic_filter top10 color_filter icon_filter blank calendar_type date_group_items].freeze
      private_constant :CRITERIA

      # Returns a new filter column with the given attributes replaced. A column has criteria of one kind, so give nil for
      # the kind it had with those of another: <tt>with(filters: nil, custom_filters: [...])</tt>.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides, as {#initialize} takes them.
      # @return [Elements::FilterColumn]
      # @raise [ArgumentError] As for {#initialize}.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        changed = super
        DslHelpers.warn_filter_kinds(changed, "Elements::FilterColumn") if changes.keys.intersect?(CRITERIA) && !Deprecation.called_from_library?
        changed
      end

      # Returns the criteria of a filter by the index of their column, each as a FilterColumn.
      # @api private
      #: (Hash[untyped, untyped] columns) -> Hash[Integer, Elements::FilterColumn]
      def self.by_index(columns)
        columns.to_h do |key, value|
          index = key.to_i
          column = case value
                   when FilterColumn then value.column_id == index ? value : value.with(column_id: index)
                   when Hash
                     DslHelpers.warn_filter_kinds(value, "Elements::FilterColumn")
                     from_spec(index, value)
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
      def blanks?
        @blank ? true : false
      end

      # Returns whether blank cells match the filter.
      #
      # @deprecated Use {#blanks?}. It will be removed in 0.5.0, as Active Support gives each object a +blank?+ with another meaning.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def blank?
        Deprecation.warn("Elements::FilterColumn#blank? will be removed in version 0.5.0. Use blanks?.")
        blanks?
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
        DslHelpers.reject_filter_names(spec) if spec[:type]
        new(**spec_keywords(spec), column_id: column_id)
      end

      # Returns the keywords of new that such a Hash stands for, without +column_id+.
      # @raise [ArgumentError] for an unknown :type.
      # @api private
      #: (Hash[Symbol, untyped] spec) -> Hash[Symbol, untyped]
      def self.spec_keywords(spec)
        type = spec[:type]
        return spec.except(:column_id) if type.nil?

        base = { hidden_button: spec[:hidden_button], show_button: spec[:show_button] }
        detail = spec.except(:type, :hidden_button, :show_button)
        # A flag that is off is not written, and a file without it holds no value.
        case type.to_sym
        when :filters then { **base, filters: Array(detail[:values]), blank: detail[:blank] || nil, calendar_type: detail[:calendar_type], date_group_items: detail[:date_group_items] }
        when :custom
          conditions = detail[:filters] || [{ operator: detail[:operator], value: detail[:value] }]
          { **base, custom_filters: conditions, custom_filters_and: (true if detail[:and] && conditions.size > 1) }
        when :dynamic then { **base, dynamic_filter: detail }
        when :top10 then { **base, top10: detail }
        when :color_filter then { **base, color_filter: detail[:cell_color] ? detail.except(:cell_color) : detail }
        when :icon_filter then { **base, icon_filter: detail }
        else raise ArgumentError, "unknown filter type: #{type.inspect}"
        end
      end

      # Returns the filter Hash of the criteria of a column, which are held as such a Hash, as the attributes of a
      # FilterColumn, or as one.
      # @api private
      #: (Integer column_id, untyped filter) -> Hash[Symbol, untyped]
      def self.spec_of(column_id, filter)
        return filter.to_spec if filter.is_a?(FilterColumn)

        filter[:type] ? filter : from_spec(column_id, filter).to_spec
      end

      # Returns the filter Hash that the worksheet writer emits (see .from_spec).
      #
      # @return [Hash{Symbol => Object}]
      # @api private
      #: () -> Hash[Symbol, untyped]
      def to_spec
        spec = if (filters && !filters.empty?) || @blank || calendar_type || (date_group_items && !date_group_items.empty?)
                 { type: :filters, values: filters || [], blank: @blank, calendar_type: calendar_type, date_group_items: date_group_items&.map(&:to_h) }.compact
               elsif custom_filters && custom_filters.size == 1 then { type: :custom, operator: custom_filters.first.operator, value: custom_filters.first.value }
               elsif custom_filters && !custom_filters.empty? then { type: :custom, filters: custom_filters.map(&:to_h), and: @custom_filters_and }.compact
               elsif dynamic_filter then { type: :dynamic, dynamic_type: dynamic_filter.type, **dynamic_filter.to_h.except(:type) }
               elsif top10 then { type: :top10, **top10.to_h }
               elsif color_filter then { type: :color_filter, **color_filter.to_h }
               elsif icon_filter then { type: :icon_filter, **icon_filter.to_h }
               else {}
               end
        spec[:hidden_button] = true if hidden_button?
        spec[:show_button] = false unless show_button?
        spec
      end
    end

    # The filter of a worksheet or a table (<autoFilter>): the range with the buttons, the criteria of its columns,
    # and how its rows are sorted.
    #
    # @example
    #   s.auto_filter = "A1:C9"
    #   s.filter_column("B", ["East", "West"])
    #   s.auto_filter.ref                       #=> "A1:C9"
    #   s.auto_filter.filter_columns[1].filters #=> ["East", "West"]
    #
    # @api public
    class AutoFilter
      include MetadataRecord

      value_attributes :ref, :filter_columns, :sort_state

      # Range of the filter with its header row, such as "A1:D10".
      attr_reader :ref #: String?
      # Criteria by the 0-based index of their column in the range; empty when every row is shown.
      attr_reader :filter_columns #: Hash[Integer, Elements::FilterColumn]
      # How the rows are sorted, or nil.
      attr_reader :sort_state #: Elements::SortState?

      # @param ref [String, nil] Range of the filter with its header row.
      # @param filter_columns [Hash{Integer => Elements::FilterColumn, Hash, Array}, nil] Criteria by the 0-based index of their column in the range.
      # @param sort_state [Elements::SortState, Hash, nil] How the rows are sorted.
      # @raise [ArgumentError] If a part is of another kind, or a Hash has an unknown key.
      #: (?ref: String?, ?filter_columns: Hash[Integer, untyped]?, ?sort_state: (Elements::SortState | Hash[Symbol, untyped])?) -> void
      def initialize(ref: nil, filter_columns: nil, sort_state: nil)
        raise ArgumentError, "filter_columns must be a Hash by column index or nil (got #{filter_columns.inspect})" unless filter_columns.nil? || filter_columns.is_a?(Hash)

        @ref = ref
        @filter_columns = FilterColumn.by_index(filter_columns || EMPTY_HASH).freeze
        @sort_state = MetadataRecord.part(SortState, :sort_state, sort_state)
        freeze
      end

      # Returns the filter that a worksheet or a table is made with, which can be given by its range alone.
      #
      # @param value [Elements::AutoFilter, Hash, String, nil]
      # @return [Elements::AutoFilter, nil]
      # @raise [ArgumentError] If it is of another kind.
      # @api private
      #: (untyped value) -> Elements::AutoFilter?
      def self.of(value)
        value.is_a?(String) ? new(ref: value) : MetadataRecord.part(self, :auto_filter, value)
      end

      # Returns the keywords given to +with+ of a worksheet or a table, which holds the criteria and the sort state of its filter
      # also under names of their own. A filter that is given replaces both, unless it is given by its range alone.
      #
      # @param changes [Hash{Symbol => Object}]
      # @param held [Elements::AutoFilter, nil] The filter that the worksheet or table has.
      # @return [Hash{Symbol => Object}]
      # @api private
      #: (Hash[Symbol, untyped] changes, Elements::AutoFilter? held) -> Hash[Symbol, untyped]
      def self.changes_apart(changes, held)
        given = changes.fetch(:auto_filter, held)
        return changes unless given.is_a?(Hash) || given.is_a?(AutoFilter)

        parts = given.to_h
        criteria = %i[filter_columns sort_state]
        replaced = changes.key?(:auto_filter) && criteria.any? { |name| parts.key?(name) } ? criteria.to_h { |name| [name, parts[name]] } : EMPTY_HASH
        { **replaced, **changes, auto_filter: parts.except(*criteria) }
      end
    end
  end
end
