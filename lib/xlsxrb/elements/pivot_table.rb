# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Data field of a PivotTable (<dataField>): a field of the source and how it is summarized.
    #
    # @example
    #   field = Elements::PivotDataField.new(name: "Sum of Sales", field: 2, subtotal: :sum)
    #   field.subtotal #=> :sum
    #
    # @api public
    class PivotDataField
      include MetadataRecord

      REMOVED_KEYWORDS = { num_fmt_id: "use :number_format_id" }.freeze # :nodoc:

      value_attributes :name, :field, :subtotal, :show_data_as, :base_field, :base_item, :number_format_id

      # Name shown for the data field, or nil.
      attr_reader :name #: String?
      # 0-based index of the field of the source (`fld`).
      attr_reader :field #: Integer?
      # How the field is summarized (`:sum`, `:count`, `:average`, etc.), or nil.
      attr_reader :subtotal #: (Symbol | String)?
      # How the value is shown (`:percent_of_total`, `:run_total`, etc.), or nil.
      attr_reader :show_data_as #: (Symbol | String)?
      # 0-based index of the base field of a calculation (`baseField`), or nil.
      attr_reader :base_field #: Integer?
      # Index of the base item of a calculation (`baseItem`), or nil.
      attr_reader :base_item #: Integer?

      # @param name [String, nil] Name shown for the data field.
      # @param field [Integer, nil] 0-based index of the field of the source.
      # @param subtotal [Symbol, String, nil] How the field is summarized; an OOXML name such as "countNums" becomes its Symbol.
      # @param show_data_as [Symbol, String, nil] How the value is shown; an OOXML name such as "percentOfTotal" becomes its Symbol.
      # @param base_field [Integer, nil] 0-based index of the base field of a calculation.
      # @param base_item [Integer, nil] Index of the base item of a calculation.
      # @param number_format_id [Integer, nil] Number format id of the values.
      #
      #: (?name: String?, ?field: Integer?, ?subtotal: (Symbol | String)?, ?show_data_as: (String | Symbol)?, ?base_field: Integer?, ?base_item: Integer?, ?number_format_id: Integer?) -> void
      def initialize(name: nil, field: nil, subtotal: nil, show_data_as: nil, base_field: nil, base_item: nil, number_format_id: nil)
        @name = name
        @field = field
        @subtotal = Enums.from_xml(:data_consolidate_function, subtotal)
        @show_data_as = Enums.from_xml(:show_data_as, show_data_as)
        @base_field = base_field
        @base_item = base_item
        @number_format_id = number_format_id
        freeze
      end

      # Returns the number format id of the values (`numFmtId`), or nil.
      attr_reader :number_format_id #: Integer?
    end

    # The style of a PivotTable (<pivotTableStyleInfo>): its name and the parts of the table that it formats.
    # @api public
    class PivotTableStyleInfo
      include MetadataRecord

      value_attributes :name, :show_row_headers, :show_column_headers, :show_row_stripes, :show_column_stripes, :show_last_column

      # Built-in or custom style name (e.g. "PivotStyleLight16").
      attr_reader :name #: String?

      #: (?name: String?, ?show_row_headers: bool?, ?show_column_headers: bool?, ?show_row_stripes: bool?, ?show_column_stripes: bool?, ?show_last_column: bool?) -> void
      def initialize(name: nil, show_row_headers: nil, show_column_headers: nil, show_row_stripes: nil, show_column_stripes: nil, show_last_column: nil)
        @name = name
        @show_row_headers = show_row_headers
        @show_column_headers = show_column_headers
        @show_row_stripes = show_row_stripes
        @show_column_stripes = show_column_stripes
        @show_last_column = show_last_column
        freeze
      end

      # Returns whether the row headers have the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_headers?
        @show_row_headers ? true : false
      end

      # Returns whether the column headers have the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_column_headers?
        @show_column_headers ? true : false
      end

      # Returns whether row stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_row_stripes?
        @show_row_stripes ? true : false
      end

      # Returns whether column stripes are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_column_stripes?
        @show_column_stripes ? true : false
      end

      # Returns whether the last column has the format of the style.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_last_column?
        @show_last_column ? true : false
      end
    end

    # Pivot table entry (<pivotTableDefinition>).
    # @api public
    class PivotTable
      include MetadataRecord

      OPTIONS_OF = :pivot_table
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        **DslHelpers::REMOVED_PIVOT_KEYWORDS.to_h { |old, name| [old, "use #{name.is_a?(Symbol) ? name.inspect : name}".freeze] },
        **%i[show_row_headers show_column_headers show_row_stripes show_column_stripes].to_h { |flag| [flag, "use style_info: { #{flag}: }".freeze] }
      }.freeze

      value_attributes(
        :name, :destination, :source_ref, :row_fields, :column_fields,
        :data_fields, :page_fields, :data_caption, :page_wrap,
        :column_grand_totals, :row_grand_totals, :style_info, :cache, :options,
        open_keywords: true
      )

      # PivotTable name.
      attr_reader :name #: String?

      # The cell, or the range in a file that Excel saved, where the pivot table is.
      attr_reader :destination #: String?
      # Source worksheet range supplying PivotCache data.
      attr_reader :source_ref #: String?
      # 0-based indexes of the fields on the row axis.
      attr_reader :row_fields #: Array[Integer]?
      # 0-based indexes of the fields on the column axis.
      attr_reader :column_fields #: Array[Integer]
      # Data fields: the fields that are summarized.
      attr_reader :data_fields #: Array[Elements::PivotDataField]?
      # Report filter page field specifications.
      attr_reader :page_fields #: Array[untyped]?
      # Label displayed for the data values header.
      attr_reader :data_caption #: String?
      # Number of page filter fields per column/row before wrapping.
      attr_reader :page_wrap #: Integer?
      # Parsed PivotCache metadata hash, or nil.
      attr_reader :cache #: Hash[Symbol, untyped]?

      # The name of the style and the parts of the pivot table that it formats, or nil for a pivot table without a style.
      attr_reader :style_info #: Elements::PivotTableStyleInfo?

      #: (?name: String?, ?destination: String?, ?source_ref: String?, ?row_fields: Array[Integer]?, ?column_fields: Array[Integer]?, ?data_fields: Array[Elements::PivotDataField | Hash[Symbol, untyped]]?, ?page_fields: Array[untyped]?, ?data_caption: String?, ?page_wrap: Integer?, ?column_grand_totals: bool?, ?row_grand_totals: bool?, ?style_info: (Elements::PivotTableStyleInfo | Hash[Symbol, untyped])?, ?cache: Hash[Symbol, untyped]?, **untyped) -> void
      def initialize(
        name: nil, destination: nil, source_ref: nil,
        row_fields: nil, column_fields: nil, data_fields: nil, page_fields: nil,
        data_caption: nil, page_wrap: nil, column_grand_totals: nil, row_grand_totals: nil,
        style_info: nil, cache: nil, **merged_opts
      )
        @name = name
        @destination = destination
        @source_ref = source_ref
        @row_fields = row_fields
        @column_fields = column_fields || []
        @data_fields = MetadataRecord.parts(PivotDataField, :data_fields, data_fields)
        @page_fields = page_fields
        @data_caption = data_caption
        @page_wrap = page_wrap
        @column_grand_totals = column_grand_totals
        @row_grand_totals = row_grand_totals
        @style_info = DslHelpers.normalize_pivot_table_style(style_info)
        @cache = cache
        @options = (merged_opts unless merged_opts.empty?)
        freeze
      end

      # Returns whether column grand totals are displayed (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def column_grand_totals?
        @column_grand_totals.nil? || @column_grand_totals ? true : false
      end

      # Returns whether row grand totals are displayed (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def row_grand_totals?
        @row_grand_totals.nil? || @row_grand_totals ? true : false
      end
    end
  end
end
