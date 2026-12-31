# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Column definition in an OpenXML table (<tableColumn>).
    # @api public
    class TableColumn
      include MetadataRecord

      REMOVED_KEYWORDS = { data_dxf_id: "use :data_differential_format_id", header_row_dxf_id: "use :header_row_differential_format_id", totals_row_dxf_id: "use :totals_row_differential_format_id", data_formula: "use :calculated_column_formula" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :id, :name, :totals_row_function, :totals_row_label, :totals_row_formula, :data_differential_format_id, :calculated_column_formula, :data_cell_style,
        :unique_name, :header_row_differential_format_id, :totals_row_differential_format_id, :header_row_cell_style, :totals_row_cell_style
      )

      FORMULA_ATTRIBUTES = %i[totals_row_formula calculated_column_formula].freeze
      private_constant :FORMULA_ATTRIBUTES
      singleton_class.prepend(FormulaValues)
      include FormulaValues::With

      # Unique column identifier within the table.
      attr_reader :id #: Integer?
      # Column header name.
      attr_reader :name #: String?
      # Totals row aggregation function (:sum, :average, :count, :custom, etc.).
      attr_reader :totals_row_function #: (Symbol | String)?
      # Literal text label displayed in the totals row.
      attr_reader :totals_row_label #: String?
      # Custom formula used when `totals_row_function` is :custom.
      attr_reader :totals_row_formula #: String?
      # Formula expression shared across the column body cells.
      attr_reader :calculated_column_formula #: String?
      # Named cell style applied to column data cells.
      attr_reader :data_cell_style #: String?
      # Name that identifies the column in a table that is mapped to XML or filled by a query.
      attr_reader :unique_name #: String?
      # Named cell style applied to the header cell of the column.
      attr_reader :header_row_cell_style #: String?
      # Named cell style applied to the totals cell of the column.
      attr_reader :totals_row_cell_style #: String?

      #: (?id: Integer?, ?name: String?, ?totals_row_function: (Symbol | String)?, ?totals_row_label: String?, ?totals_row_formula: String?, ?data_differential_format_id: Integer?, ?calculated_column_formula: String?, ?data_cell_style: String?, ?unique_name: String?, ?header_row_differential_format_id: Integer?, ?totals_row_differential_format_id: Integer?, ?header_row_cell_style: String?, ?totals_row_cell_style: String?) -> void
      def initialize(id: nil, name: nil, totals_row_function: nil, totals_row_label: nil, totals_row_formula: nil, data_differential_format_id: nil, calculated_column_formula: nil, data_cell_style: nil,
                     unique_name: nil, header_row_differential_format_id: nil, totals_row_differential_format_id: nil, header_row_cell_style: nil, totals_row_cell_style: nil)
        @id = id
        @name = name
        @totals_row_function = Enums.from_xml(:totals_row_function, totals_row_function)
        @totals_row_label = totals_row_label
        @totals_row_formula = totals_row_formula
        @data_differential_format_id = data_differential_format_id
        @calculated_column_formula = calculated_column_formula
        @data_cell_style = data_cell_style
        @unique_name = unique_name
        @header_row_differential_format_id = header_row_differential_format_id
        @totals_row_differential_format_id = totals_row_differential_format_id
        @header_row_cell_style = header_row_cell_style
        @totals_row_cell_style = totals_row_cell_style
        freeze
      end

      # Returns the index of the differential format of the totals cell of the column, or nil.
      attr_reader :totals_row_differential_format_id #: Integer?

      # Returns the index of the differential format of the header cell of the column, or nil.
      attr_reader :header_row_differential_format_id #: Integer?

      # Returns the index of the differential format of the data cells of the column, or nil.
      attr_reader :data_differential_format_id #: Integer?
    end

    # Table style information (<tableStyleInfo>).
    # @api public
    class TableStyleInfo
      include MetadataRecord

      value_attributes :name, :show_first_column, :show_last_column, :show_row_stripes, :show_column_stripes

      # Built-in or custom table style name (e.g. "TableStyleMedium2").
      attr_reader :name #: String?

      #: (?name: String?, ?show_first_column: bool?, ?show_last_column: bool?, ?show_row_stripes: bool?, ?show_column_stripes: bool?) -> void
      def initialize(name: nil, show_first_column: nil, show_last_column: nil, show_row_stripes: nil, show_column_stripes: nil)
        @name = name
        @show_first_column = show_first_column
        @show_last_column = show_last_column
        @show_row_stripes = show_row_stripes
        @show_column_stripes = show_column_stripes
        freeze
      end

      # Returns whether first column is formatted distinctly.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_first_column?
        @show_first_column ? true : false
      end

      # Returns whether last column is formatted distinctly.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_last_column?
        @show_last_column ? true : false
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
    end

    # OpenXML Table (<table id=... ref=...>).
    # @api public
    class Table
      include MetadataRecord

      value_attributes :id, :name, :display_name, :ref, :totals_row_count, :header_row_count, :columns, :style_info, :auto_filter, :totals_row_shown,
                       :filter_columns, :sort_state, :comment, :header_row_differential_format_id, :data_differential_format_id, :totals_row_differential_format_id,
                       :header_row_border_differential_format_id, :table_border_differential_format_id, :totals_row_border_differential_format_id,
                       :header_row_cell_style, :data_cell_style, :totals_row_cell_style,
                       extra_keywords: %i[header_row_shown]

      REMOVED_KEYWORDS = DslHelpers::REMOVED_TABLE_KEYWORDS.to_h { |old, name| [old, "use #{name.is_a?(Symbol) ? name.inspect : name}".freeze] }.freeze
      private_constant :REMOVED_KEYWORDS

      # Takes the columns as {WorksheetBuilder#table} does, and lets the display name and the range of
      # the filter, which Excel compares with the table, follow a new name and a new range.
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        changed = super(**DslHelpers.held_table_changes(changes, self))
        # What a table with an id had already is not given by the caller.
        given = id ? changes.slice(*DslHelpers::TABLE_LOOKS) : { style_info: @style_info, auto_filter: @auto_filter, **changes }
        DslHelpers.warn_bare_table(changed, given, id ? given.keys : DslHelpers::TABLE_LOOKS) unless Deprecation.called_from_library?
        changed
      end

      # Number of the table, which no other table of the workbook has.
      attr_reader :id #: Integer?
      # Internal table name.
      attr_reader :name #: String?
      # User-facing display name used in structured references.
      attr_reader :display_name #: String?
      # Range reference covered by the table (e.g. "A1:D10").
      attr_reader :ref #: String?
      # Number of totals rows at the bottom of the table.
      attr_reader :totals_row_count #: Integer?
      # Number of header rows at the top of the table.
      attr_reader :header_row_count #: Integer?
      # Column definitions within the table.
      attr_reader :columns #: Array[Elements::TableColumn]
      # Criteria of the filter by the 0-based index of their column in the table, as {Worksheet#filter_columns} holds them, or nil.
      attr_reader :filter_columns #: Hash[Integer, Elements::FilterColumn]?
      # How the rows of the table are sorted, or nil.
      attr_reader :sort_state #: Elements::SortState?
      # Comment of the table in the Name Manager of Excel.
      attr_reader :comment #: String?
      # Index of the differential format of the header row.
      attr_reader :header_row_differential_format_id #: Integer?
      # Index of the differential format of the data rows.
      attr_reader :data_differential_format_id #: Integer?
      # Index of the differential format of the totals row.
      attr_reader :totals_row_differential_format_id #: Integer?
      # Index of the differential format that holds the borders of the header row.
      attr_reader :header_row_border_differential_format_id #: Integer?
      # Index of the differential format that holds the borders around the table.
      attr_reader :table_border_differential_format_id #: Integer?
      # Index of the differential format that holds the borders of the totals row.
      attr_reader :totals_row_border_differential_format_id #: Integer?
      # Named cell style of the header row.
      attr_reader :header_row_cell_style #: String?
      # Named cell style of the data rows.
      attr_reader :data_cell_style #: String?
      # Named cell style of the totals row.
      attr_reader :totals_row_cell_style #: String?

      # Returns the filter with its criteria and the sort state of the table, or nil for a table without one. {#to_h} has
      # `auto_filter: false` for a table that was made without a filter, and for one of a workbook that has none.
      # @return [Elements::AutoFilter, nil]
      # @api public
      #: () -> Elements::AutoFilter?
      def auto_filter
        @auto_filter || nil
      end

      # Returns the style, or nil for a table without one. A table that was made without `style_info:`
      # returns nil too, and is written with the default style; {#to_h} has `style_info: false` for a
      # table that was made without a style, and for one of a workbook that has none.
      #
      # @return [Elements::TableStyleInfo, nil]
      # @api public
      #: () -> Elements::TableStyleInfo?
      def style_info
        @style_info || nil
      end

      # @rbs %a{rbs:test:skip}
      #: (?id: Integer?, ?name: String?, ?display_name: String?, ?ref: String?, ?totals_row_count: Integer?, ?header_row_count: Integer?, ?columns: Array[Elements::TableColumn | Hash[Symbol, untyped] | String | Symbol]?, ?style_info: (Elements::TableStyleInfo | Hash[Symbol, untyped] | bool)?, ?auto_filter: (Elements::AutoFilter | Hash[Symbol, untyped] | String | bool)?, ?totals_row_shown: bool?, ?header_row_shown: bool?, ?filter_columns: Hash[Integer, Elements::FilterColumn | Hash[Symbol, untyped] | Array[untyped]]?, ?sort_state: (Elements::SortState | Hash[Symbol, untyped])?, ?comment: String?, ?header_row_differential_format_id: Integer?, ?data_differential_format_id: Integer?, ?totals_row_differential_format_id: Integer?, ?header_row_border_differential_format_id: Integer?, ?table_border_differential_format_id: Integer?, ?totals_row_border_differential_format_id: Integer?, ?header_row_cell_style: String?, ?data_cell_style: String?, ?totals_row_cell_style: String?) -> void
      def initialize(id: nil, name: nil, display_name: nil, ref: nil, totals_row_count: nil, header_row_count: nil, columns: nil, style_info: nil, auto_filter: nil, totals_row_shown: nil, header_row_shown: nil,
                     filter_columns: nil, sort_state: nil, comment: nil, header_row_differential_format_id: nil, data_differential_format_id: nil, totals_row_differential_format_id: nil,
                     header_row_border_differential_format_id: nil, table_border_differential_format_id: nil, totals_row_border_differential_format_id: nil,
                     header_row_cell_style: nil, data_cell_style: nil, totals_row_cell_style: nil)
        @id = id
        @name = name
        @display_name = display_name
        @ref = ref
        @totals_row_count = row_count(totals_row_count, totals_row_shown)
        @header_row_count = row_count(header_row_count, header_row_shown)
        held = (columns || []).map do |column|
          case column
          when TableColumn then column
          when String, Symbol then TableColumn.new(name: column.to_s)
          else TableColumn.new(**column)
          end
        end
        # The numbers that the file gets.
        numbers = DslHelpers.own_numbers(held.map(&:id))
        @columns = held.zip(numbers).map { |column, number| column.id ? column : column.with(id: number) }
        @style_info = case style_info
                      when Hash then TableStyleInfo.new(**style_info)
                      else style_info
                      end
        # A table with an id is one of a workbook, and has only the filter and the style that it holds.
        bare = id ? false : nil
        @style_info ||= bare if @style_info.nil?
        filter = case auto_filter
                 when nil, false then nil
                 when true then (AutoFilter.new(ref: DslHelpers.table_filter_ref(ref, @totals_row_count)) if ref)
                 else AutoFilter.of(auto_filter)
                 end
        @totals_row_shown = totals_row_shown
        filter_columns ||= filter&.filter_columns || EMPTY_HASH
        @filter_columns = (FilterColumn.by_index(filter_columns).freeze unless filter_columns.empty?)
        @sort_state = MetadataRecord.part(SortState, :sort_state, sort_state || filter&.sort_state)
        @auto_filter = if filter
                         AutoFilter.new(ref: filter.ref, filter_columns: @filter_columns, sort_state: @sort_state)
                       else
                         (auto_filter == false ? false : bare)
                       end
        @comment = comment
        @header_row_differential_format_id = header_row_differential_format_id
        @data_differential_format_id = data_differential_format_id
        @totals_row_differential_format_id = totals_row_differential_format_id
        @header_row_border_differential_format_id = header_row_border_differential_format_id
        @table_border_differential_format_id = table_border_differential_format_id
        @totals_row_border_differential_format_id = totals_row_border_differential_format_id
        @header_row_cell_style = header_row_cell_style
        @data_cell_style = data_cell_style
        @totals_row_cell_style = totals_row_cell_style
        freeze
        DslHelpers.warn_bare_table(self, { style_info: style_info, auto_filter: auto_filter }) unless Deprecation.called_from_library?(through: "new")
      end

      # The number of header or totals rows: +count+, or 1 or 0 from the flag that shows the row.
      #: (Integer? count, bool? shown) -> Integer?
      def row_count(count, shown)
        return count unless count.nil?

        case shown
        when nil then nil
        when false then 0
        else 1
        end
      end
      private :row_count

      # Returns whether the table totals row is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def totals_row_shown?
        return @totals_row_shown ? true : false unless @totals_row_shown.nil?

        totals_row_count.to_i.positive?
      end

      # Returns whether the table header row is shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def header_row_shown?
        header_row_count.nil? || header_row_count.to_i.positive?
      end
    end
  end
end
