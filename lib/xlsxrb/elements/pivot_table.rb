# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # What the parts of a pivot table say about each other. Pivot tables that are built, streamed, changed
    # with +with+, and written are completed here, so that all of them hold what the file holds.
    #
    # @api private
    module PivotParts # :nodoc: all
      # The axes that follow from the lists of fields of a pivot table.
      FIELD_AXES = %i[row column page].freeze
      # The names that +field_attrs:+ has for the attributes of a field of the cache.
      CACHE_FIELD_KEYS = { cache_number_format_id: :number_format_id, cache_caption: :caption, cache_formula: :formula }.freeze
      # The attributes of a pivot table that the others do not follow from.
      LOOSE = %i[name destination style_info].freeze
      # A date and a time in a file. What follows them is left out, as in a cell.
      DATE_TEXT = /\A(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d))?/
      # The name of a sheet that a reference has without quotes.
      PLAIN_SHEET = /\A[\p{L}_][\p{L}\p{N}_]*\z/
      private_constant :FIELD_AXES, :CACHE_FIELD_KEYS, :LOOSE, :DATE_TEXT, :PLAIN_SHEET

      # Returns a flag as a file holds it, which leaves out one that is as the default.
      #: (untyped value, bool default) -> untyped
      def self.flag(value, default)
        value unless value == default
      end

      #: (Array[untyped]? list) -> Array[untyped]?
      def self.filled(list)
        list unless list.nil? || list.empty?
      end

      #: (Symbol name, untyped list) -> Array[untyped]?
      def self.values(name, list)
        return if list.nil?
        raise ArgumentError, "#{name} must be an Array or nil (got #{list.inspect})" unless list.is_a?(Array)

        list.map { |item| value(item) }
      end

      #: (untyped records) -> Array[Array[untyped]]?
      def self.records(records)
        return if records.nil?
        raise ArgumentError, "records must be an Array or nil (got #{records.inspect})" unless records.is_a?(Array)

        filled(records.map { |record| values(:record, record) || [] })
      end

      # Returns a value of a field as a file gives it: text, a number, true, false, nil, a Date, or a UTC Time.
      #: (untyped value) -> untyped
      def self.value(value)
        case value
        when nil, true, false, Integer then value
        when Numeric then value.to_f
        when Date, Time then date(value.strftime("%Y-%m-%dT%H:%M:%S"))
        else value.to_s
        end
      end

      # Returns the number that a file has as text, an Integer if it has no fraction.
      #: (String text) -> (Integer | Float)
      def self.number(text)
        text.match?(/\A-?\d+\z/) ? text.to_i : text.to_f
      end

      # Returns the Date or the Time that a file has as text, as a cell with it has, or the text if it is none.
      #: (String text) -> (Date | Time | String)
      def self.date(text)
        year, month, day, hour, minute, second = text.match(DATE_TEXT)&.captures&.map(&:to_i) #: Array[untyped]
        return text unless Date.valid_date?(year, month, day) && hour < 24 && minute < 60 && second < 60

        [hour, minute, second].all?(&:zero?) ? Date.new(year, month, day) : Time.utc(year, month, day, hour, minute, second).freeze
      end

      # Returns the source range of a cache with its sheet, or nil.
      #: (PivotCache cache) -> String?
      def self.source_ref(cache)
        sheet = cache.source_sheet
        return cache.source_ref unless sheet && cache.source_ref

        plain = sheet.match?(PLAIN_SHEET) && !DslHelpers.canonical_range(sheet)
        "#{plain ? sheet : DslHelpers.quote_sheet_name(sheet)}!#{cache.source_ref}".freeze
      end

      # Returns +cache+ with the source and the names that are given next to it.
      #: (PivotCache? cache, untyped source_ref, String? source_name, untyped field_names) -> PivotCache?
      def self.sourced(cache, source_ref, source_name, field_names)
        return cache unless source_ref || source_name || field_names

        cache ||= PivotCache.new
        if source_ref
          sheet, _, range = source_ref.to_s.rpartition("!")
          cache = cache.with(source_sheet: (DslHelpers.unquoted_sheet_name(sheet) unless sheet.empty?), source_ref: range, source_name: nil)
        end
        cache = cache.with(source_name: source_name) if source_name
        return cache unless field_names

        cache.with(fields: field_names.each_with_index.map { |name, index| cache.fields.fetch(index) { PivotCacheField.new }.with(name: name&.to_s) })
      end

      # Returns the fields of an axis as indexes.
      #: (untyped fields, Array[String]? names) -> Array[Integer]
      def self.indexes(fields, names)
        (fields || []).map { |field| DslHelpers.resolve_pivot_field(field, names) }
      end

      # Returns the page fields or the data fields with the fields that they name as indexes.
      #: (untyped klass, Symbol key, untyped fields, Array[String]? names) -> Array[untyped]
      def self.fields(klass, key, fields, names)
        fields = fields.map { |field| DslHelpers.pivot_field_entry(field) } if fields.is_a?(Array)
        (MetadataRecord.parts(klass, key, fields) || []).map do |part|
          named = part.to_h.slice(:field, :base_field).select { |_, field| DslHelpers.text?(field) }
          part.with(**named.transform_values { |field| DslHelpers.resolve_pivot_field(field, names) })
        end
      end

      # Returns how many fields the source of a pivot table has.
      #: (PivotTable table) -> Integer
      def self.field_count(table)
        cache = table.cache
        return cache.fields.size unless cache.nil? || cache.fields.empty?

        used = [*table.row_fields, *table.column_fields, *table.page_fields.map(&:field), *table.data_fields.map(&:field)]
        DslHelpers.pivot_field_count(cache&.source_ref, nil, used.compact)
      end

      # Checks what +items:+ and +field_attrs:+ give: the fields are ones that the pivot table has, and +fields:+ takes
      # each value of +field_attrs:+.
      #
      # @raise [ArgumentError] If they are not.
      #: (Integer count, Hash[untyped, untyped]? items, untyped attributes) -> void
      def self.check_field_options(count, items, attributes)
        attributes = attributes.each_with_index.to_h { |given, index| [index, given] } if attributes.is_a?(Array)
        { items: items || {}, field_attrs: attributes || {} }.each do |key, given|
          lost = given.compact.keys.reject { |field| field.is_a?(Integer) && field.between?(0, count - 1) }
          next if lost.empty?

          raise ArgumentError, "pivot_table #{key}: takes the index of a field, from 0 to #{count - 1}, got #{lost.map(&:inspect).join(", ")}"
        end
        attributes&.compact&.each_value { |given| check_field_values(given) }
      end

      #: (Hash[Symbol, untyped] given) -> void
      def self.check_field_values(given)
        of_cache, own = given.partition { |key, _| CACHE_FIELD_KEYS.key?(key) }.map(&:to_h)
        { fields: own, cache_fields: of_cache.transform_keys(CACHE_FIELD_KEYS) }.each do |kind, values|
          DslHelpers.pivot_part_list(kind, [values], "pivot_table field_attrs")
        end
      end
      private_class_method :check_field_values

      # Returns the cache and the fields of a pivot table with the values that +items:+ gives for its fields, and
      # with the attributes of +field_attrs:+.
      #: (PivotTable table, Hash[Integer, Array[untyped]?]? items, untyped attributes) -> [PivotCache, Array[PivotField]]
      def self.with_items(table, items, attributes)
        cache = table.cache || PivotCache.new
        places = 0...field_count(table)
        cache_fields = places.map { |index| cache.fields.fetch(index) { PivotCacheField.new } }
        fields = places.map { |index| table.fields.fetch(index) { PivotField.new } }
        places.each do |index|
          given = (attributes && attributes[index]) || {}
          of_cache, own = given.partition { |key, _| CACHE_FIELD_KEYS.key?(key) }.map(&:to_h)
          list = items && items[index]
          of_cache = of_cache.transform_keys(CACHE_FIELD_KEYS)
          of_cache[:shared_items] = list if list
          cache_fields[index] = cache_fields.fetch(index).with(**of_cache)
          fields[index] = fields.fetch(index).with(**own)
          fields[index] = with_item_list(fields.fetch(index), cache_fields.fetch(index)) if list
        end
        cache = cache.with(fields: cache_fields)
        [items ? cache.with(records: item_records(cache_fields)) : cache, fields]
      end

      # Returns records in which each of the values of the fields is once.
      #: (Array[PivotCacheField] cache_fields) -> Array[Array[untyped]]
      def self.item_records(cache_fields)
        lists = cache_fields.map(&:shared_items)
        Array.new(lists.map(&:size).max.to_i) do |row|
          lists.map { |list| list.empty? ? 0 : list.fetch(row, list.first) }
        end
      end

      # Returns a field with an item for each of its values, and with the default subtotal.
      #: (PivotField field, PivotCacheField cache_field) -> PivotField
      def self.with_item_list(field, cache_field)
        items = cache_field.shared_items.each_index.map { |index| PivotItem.new(index: index) }
        field.with(items: field.default_subtotal? ? [*items, PivotItem.new(type: :default)] : items)
      end

      # Returns the fields of a pivot table with the axis, and whether they are data fields, as the lists of
      # its fields say it.
      #: (PivotTable table) -> Array[PivotField]
      def self.placed(table)
        axes = {} #: Hash[Integer?, Symbol]
        FIELD_AXES.zip([table.row_fields, table.column_fields, table.page_fields.map(&:field)]) { |axis, fields| fields.each { |field| axes[field] ||= axis } }
        data = table.data_fields.map(&:field)
        table.fields.each_with_index.map do |field, index|
          axis = axes[index] || (field.axis unless FIELD_AXES.include?(field.axis))
          field.axis == axis && field.data_field? == data.include?(index) ? field : field.with(axis: axis, data_field: data.include?(index))
        end
      end

      # Returns a pivot table with all that its file holds of it.
      #
      # @param table [PivotTable]
      # @param sheet [String, nil] The sheet of the pivot table, which is the one of a source without a sheet.
      # @param number [Integer, nil] The number of the pivot table on its sheet, for the name of one without.
      #: (PivotTable table, ?sheet: String?, ?number: Integer?) -> PivotTable
      def self.completed(table, sheet: nil, number: nil)
        data = table.data_fields.map { |field| data_field(field, table.field_names) }
        row, column = DslHelpers.pivot_axes(table.row_fields, table.column_fields, data.size, table.data_on_rows?)
        rows, columns = page_counts(table)
        cache = completed_cache(table, data, sheet)
        completed = PivotTable.new(
          **attributes(table), cache: cache, row_fields: row, column_fields: column, data_fields: data,
                               fields: Array.new(field_count(table)) { |index| table.fields.fetch(index) { PivotField.new } },
                               name: table.name || ("PivotTable#{number}" if number), destination: table.destination || "E#{table.page_fields.empty? ? 1 : rows + 2}",
                               data_caption: table.data_caption || caption(data), row_page_count: rows, column_page_count: columns,
                               first_header_row: table.first_header_row || 1, first_data_row: table.first_data_row || 1, first_data_column: table.first_data_column || 1
        )
        completed = PivotTable.new(**attributes(completed), fields: listed_fields(completed.fields, cache.fields))
        completed.eql?(table) ? table : completed
      end

      #: (PivotTable table) -> Hash[Symbol, untyped]
      def self.attributes(table)
        table.deconstruct_keys(nil)
      end

      #: (PivotDataField field, Array[String]? names) -> PivotDataField
      def self.data_field(field, names)
        subtotal = field.subtotal || :sum
        field.with(subtotal: subtotal, name: field.name || DslHelpers.pivot_data_field_name(subtotal, field.field.to_i, names))
      end

      #: (Array[PivotDataField] data) -> String?
      def self.caption(data)
        data.empty? ? "Values" : data.fetch(0).name
      end

      # Returns the cache of a pivot table with a name for every field, and with its source as a file states it:
      # a name stands for the sheet and the range, as Excel does not open a file with both.
      #: (PivotTable table, Array[PivotDataField] data, String? sheet) -> PivotCache
      def self.completed_cache(table, data, sheet)
        cache = table.cache || PivotCache.new
        count = field_count(table)
        named = data.reverse.to_h { |field| [field.field, field.name] }
        fields = Array.new(count) do |index|
          field = cache.fields.fetch(index) { PivotCacheField.new }
          field.name ? field : field.with(name: named[index] || "Field#{index + 1}")
        end
        sheet = nil unless DslHelpers.pivot_source_header(cache.source_ref)
        cache.with(
          source_type: cache.source_type || :worksheet, fields: fields, records: (cache.records if cache.records&.all? { |record| record.size == count }),
          source_sheet: (cache.source_sheet || sheet unless cache.source_name), source_ref: (cache.source_ref unless cache.source_name)
        )
      end

      # Returns the fields of a pivot table with the items that Excel needs for one on an axis. Without known
      # items there is the default subtotal alone, and Excel fills in the others when it refreshes the cache.
      #: (Array[PivotField] fields, untyped cache_fields) -> Array[PivotField]
      def self.listed_fields(fields, cache_fields)
        fields.zip(cache_fields).map do |field, cache_field|
          !field.items.empty? || !FIELD_AXES.include?(field.axis) ? field : with_item_list(field, cache_field)
        end
      end

      # Returns the rows and the columns that the page fields of a pivot table take.
      #: (PivotTable table) -> Array[untyped]
      def self.page_counts(table)
        given = [table.row_page_count, table.column_page_count]
        count = table.page_fields.size
        return given if count.zero? || given.all?

        wrap = table.page_wrap.to_i
        lines = wrap.positive? ? [[count, wrap].min, (count / wrap.to_f).ceil] : [count, 1]
        table.page_over_then_down? ? lines.reverse : lines
      end

      # Returns the attributes of a pivot table after +with+, with those that follow from the changes.
      #: (PivotTable table, Hash[Symbol, untyped] changes) -> Hash[Symbol, untyped]
      def self.changed(table, changes)
        # What the pivot table holds already, as itself or as its Hash, is no change.
        held = table.to_h
        parts = attributes(table)
        changes = changes.reject { |name, value| held.key?(name) && [held[name], parts[name]].include?(value) }
        # A pivot table that was given without its fields is completed when it is written.
        return changes if table.fields.empty? || (changes.keys - LOOSE).empty?

        changed = PivotTable.new(**attributes(table), **stale(table, changes), **changes)
        # A default subtotal that stands alone is of a field on an axis only.
        fields = changed.fields.map { |field| field.axis.nil? && field.items == [PivotItem.new(type: :default)] ? field.with(items: nil) : field }
        attributes(completed(PivotTable.new(**attributes(changed), fields: fields)))
      end

      # Returns the attributes that followed from what +changes+ replace, as they are before they are completed.
      #: (PivotTable table, Hash[Symbol, untyped] changes) -> Hash[Symbol, untyped]
      def self.stale(table, changes)
        stale = {} #: Hash[Symbol, untyped]
        stale[:data_caption] = nil if table.data_caption == caption(table.data_fields)
        stale.update(row_page_count: nil, column_page_count: nil) if %i[page_fields page_wrap page_over_then_down].any? { |key| changes.key?(key) }
        values = DslHelpers::PIVOT_VALUES_FIELD
        moved = changes.key?(:data_on_rows) || (changes.key?(:data_fields) && [*changes.fetch(:data_fields)].size < 2)
        { row_fields: :column_fields, column_fields: :row_fields }.each do |key, other|
          stale[key] = table.public_send(key) - [values] if moved || [*changes[other]].include?(values)
        end
        stale
      end
    end

    # Data field of a PivotTable (<dataField>): a field of the source and how it is summarized.
    #
    # @example
    #   field = Elements::PivotDataField.new(name: "Sum of Sales", field: 2, subtotal: :sum)
    #   field.subtotal #=> :sum
    #
    # @api public
    class PivotDataField
      include MetadataRecord

      REMOVED_KEYWORDS = { num_fmt_id: "use :number_format_id", fld: "use :field" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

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
      # @param field [Integer, String, Symbol, nil] 0-based index of the field of the source. A pivot table takes its name too, and holds the index.
      # @param subtotal [Symbol, String, nil] How the field is summarized; an OOXML name such as "countNums" becomes its Symbol.
      # @param show_data_as [Symbol, String, nil] How the value is shown; an OOXML name such as "percentOfTotal" becomes its Symbol.
      # @param base_field [Integer, String, Symbol, nil] 0-based index of the base field of a calculation, or its name, as for +field+.
      # @param base_item [Integer, nil] Index of the base item of a calculation.
      # @param number_format_id [Integer, nil] Number format id of the values.
      #
      #: (?name: String?, ?field: (Integer | String | Symbol)?, ?subtotal: (Symbol | String)?, ?show_data_as: (String | Symbol)?, ?base_field: (Integer | String | Symbol)?, ?base_item: Integer?, ?number_format_id: Integer?) -> void
      def initialize(name: nil, field: nil, subtotal: nil, show_data_as: nil, base_field: nil, base_item: nil, number_format_id: nil)
        @name = name
        @field = field #: untyped
        @subtotal = Enums.from_xml(:data_consolidate_function, subtotal)
        @show_data_as = Enums.from_xml(:show_data_as, show_data_as)
        @base_field = base_field #: untyped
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

    # An item of a field of a PivotTable (<item>): one of the values of the field, or a subtotal.
    # @api public
    class PivotItem
      include MetadataRecord

      REMOVED_KEYWORDS = { x: "use :index", t: "use :type" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :index, :type

      # 0-based index of the value among the shared items of the field in the cache, or nil for a subtotal.
      attr_reader :index #: Integer?
      # What a subtotal shows (`:default`, `:sum`, `:count_a`, etc.), or nil for a value.
      attr_reader :type #: (Symbol | String)?

      # @param index [Integer, nil] 0-based index of the value among the shared items of the field.
      # @param type [Symbol, String, nil] What a subtotal shows; an OOXML name such as "stdDev" becomes its Symbol.
      #: (?index: Integer?, ?type: (Symbol | String)?) -> void
      def initialize(index: nil, type: nil)
        @index = index
        @type = Enums.from_xml(:pivot_item_type, type)
        freeze
      end
    end

    # A field of a PivotTable (<pivotField>): one column of the source, and how the table shows it.
    #
    # @example
    #   field = Elements::PivotField.new(axis: :row, items: [{ index: 0 }, { index: 1 }, { type: :default }])
    #   field.axis               #=> :row
    #   field.items.map(&:index) #=> [0, 1, nil]
    #   field.items.last.type    #=> :default
    #
    # @api public
    class PivotField
      include MetadataRecord

      value_attributes(
        :axis, :data_field, :name, :show_all, :compact, :outline, :subtotal_top, :number_format_id, :sort_type,
        :default_subtotal, :insert_blank_row, :insert_page_break, :include_new_items_in_filter, :items
      )
      value_lists :items

      # Where the field stands (`:row`, `:column`, `:page`, or `:values`), or nil. In a pivot table
      # it follows from the row, column, and page fields of the table.
      attr_reader :axis #: (Symbol | String)?
      # Name shown for the field in place of the one in the cache, or nil.
      attr_reader :name #: String?
      # Number format id of the field, or nil.
      attr_reader :number_format_id #: Integer?
      # How the items are sorted (`:manual`, `:ascending`, or `:descending`), or nil.
      attr_reader :sort_type #: (Symbol | String)?
      # The items of the field, with its subtotals.
      attr_reader :items #: Array[Elements::PivotItem]

      # @param axis [Symbol, String, nil] Where the field stands.
      # @param data_field [Boolean, nil] Whether the field is summarized.
      # @param name [String, nil] Name shown for the field.
      # @param show_all [Boolean, nil] Whether items without data are shown.
      # @param compact [Boolean, nil] Whether the field shares one column with the next row fields.
      # @param outline [Boolean, nil] Whether the items are shown in outline form.
      # @param subtotal_top [Boolean, nil] Whether subtotals are at the top of a group.
      # @param number_format_id [Integer, nil] Number format id of the field.
      # @param sort_type [Symbol, String, nil] How the items are sorted.
      # @param default_subtotal [Boolean, nil] false for a field without the default subtotal.
      # @param insert_blank_row [Boolean, nil] Whether a blank row follows each item.
      # @param insert_page_break [Boolean, nil] Whether a page break follows each item.
      # @param include_new_items_in_filter [Boolean, nil] Whether a manual filter shows new items.
      # @param items [Array<Elements::PivotItem, Hash>, nil] The items of the field.
      #: (?axis: (Symbol | String)?, ?data_field: bool?, ?name: String?, ?show_all: bool?, ?compact: bool?, ?outline: bool?, ?subtotal_top: bool?, ?number_format_id: Integer?, ?sort_type: (Symbol | String)?, ?default_subtotal: bool?, ?insert_blank_row: bool?, ?insert_page_break: bool?, ?include_new_items_in_filter: bool?, ?items: Array[Elements::PivotItem | Hash[Symbol, untyped]]?) -> void
      def initialize(
        axis: nil, data_field: nil, name: nil, show_all: nil, compact: nil, outline: nil, subtotal_top: nil, number_format_id: nil, sort_type: nil,
        default_subtotal: nil, insert_blank_row: nil, insert_page_break: nil, include_new_items_in_filter: nil, items: nil
      )
        @axis = Enums.from_xml(:pivot_axis, axis)
        @data_field = PivotParts.flag(data_field, false)
        @name = name
        # The file states this flag, as it is true for a field that does not.
        @show_all = show_all.nil? ? false : show_all
        @compact = compact
        @outline = outline
        @subtotal_top = subtotal_top
        @number_format_id = number_format_id
        @sort_type = Enums.from_xml(:pivot_field_sort_type, sort_type)
        @default_subtotal = PivotParts.flag(default_subtotal, true)
        @insert_blank_row = PivotParts.flag(insert_blank_row, false)
        @insert_page_break = PivotParts.flag(insert_page_break, false)
        @include_new_items_in_filter = PivotParts.flag(include_new_items_in_filter, false)
        @items = MetadataRecord.list(PivotItem, :items, items)
        freeze
      end

      # Returns whether the field is summarized.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_field?
        @data_field ? true : false
      end

      # Returns whether items without data are shown.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_all?
        @show_all ? true : false
      end

      # Returns whether the field shares one column with the next row fields (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def compact?
        !@compact.equal?(false)
      end

      # Returns whether the items are shown in outline form (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        !@outline.equal?(false)
      end

      # Returns whether subtotals are at the top of a group (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def subtotal_top?
        !@subtotal_top.equal?(false)
      end

      # Returns whether the field has the default subtotal (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def default_subtotal?
        !@default_subtotal.equal?(false)
      end

      # Returns whether a blank row follows each item.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def insert_blank_row?
        @insert_blank_row ? true : false
      end

      # Returns whether a page break follows each item.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def insert_page_break?
        @insert_page_break ? true : false
      end

      # Returns whether a manual filter shows new items.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def include_new_items_in_filter?
        @include_new_items_in_filter ? true : false
      end
    end

    # A page field of a PivotTable (<pageField>), which filters the table: a report filter.
    # @api public
    class PivotPageField
      include MetadataRecord

      value_attributes :field, :item, :hierarchy, :name, :caption

      # 0-based index of the field of the source (`fld`).
      attr_reader :field #: Integer?
      # 0-based index of the item that is shown, or nil for all items.
      attr_reader :item #: Integer?
      # Index of the OLAP hierarchy (`hier`), or nil. -1 stands for none.
      attr_reader :hierarchy #: Integer?
      # Unique name of the OLAP hierarchy, or nil.
      attr_reader :name #: String?
      # Name shown for the OLAP hierarchy (`cap`), or nil.
      attr_reader :caption #: String?

      # @param field [Integer, String, Symbol, nil] 0-based index of the field of the source. A pivot table takes its name too, and holds the index.
      # @param item [Integer, nil] 0-based index of the item that is shown.
      # @param hierarchy [Integer, nil] Index of the OLAP hierarchy.
      # @param name [String, nil] Unique name of the OLAP hierarchy.
      # @param caption [String, nil] Name shown for the OLAP hierarchy.
      #: (?field: (Integer | String | Symbol)?, ?item: Integer?, ?hierarchy: Integer?, ?name: String?, ?caption: String?) -> void
      def initialize(field: nil, item: nil, hierarchy: nil, name: nil, caption: nil)
        @field = field #: untyped
        @item = item
        @hierarchy = hierarchy
        @name = name
        @caption = caption
        freeze
      end
    end

    # A field in the cache of a PivotTable (<cacheField>): a column of the source, and its values.
    # @api public
    class PivotCacheField
      include MetadataRecord

      value_attributes :name, :number_format_id, :caption, :formula, :shared_items
      value_lists :shared_items

      # Name of the field, which is the text of its header cell.
      attr_reader :name #: String?
      # Number format id of the values.
      attr_reader :number_format_id #: Integer?
      # Caption of the field, or nil.
      attr_reader :caption #: String?
      # Formula of a calculated field, or nil.
      attr_reader :formula #: String?
      # The different values of the field, which the items of the pivot table stand for. A date is a Date or a UTC Time.
      attr_reader :shared_items #: Array[untyped]

      # @param name [String, nil] Name of the field.
      # @param number_format_id [Integer, nil] Number format id of the values; 0 is the general format.
      # @param caption [String, nil] Caption of the field.
      # @param formula [String, nil] Formula of a calculated field.
      # @param shared_items [Array<Object>, nil] The different values of the field.
      #: (?name: String?, ?number_format_id: Integer?, ?caption: String?, ?formula: String?, ?shared_items: Array[untyped]?) -> void
      def initialize(name: nil, number_format_id: nil, caption: nil, formula: nil, shared_items: nil)
        @name = name
        @number_format_id = number_format_id || 0
        @caption = caption
        @formula = formula
        @shared_items = PivotParts.values(:shared_items, shared_items) || EMPTY_ARRAY
        freeze
      end
    end

    # The cache of a PivotTable (<pivotCacheDefinition>): its source, the fields of the source, and
    # the settings of the cache.
    #
    # @example
    #   pivot = Elements::PivotTable.new(source_ref: "Data!A1:C7", field_names: %w[Region Quarter Sales])
    #   pivot.cache.source_sheet       #=> "Data"
    #   pivot.cache.source_ref         #=> "A1:C7"
    #   pivot.cache.fields.map(&:name) #=> ["Region", "Quarter", "Sales"]
    #
    # @api public
    class PivotCache
      include MetadataRecord

      value_attributes(
        :source_type, :source_sheet, :source_ref, :source_name, :fields, :records,
        :save_data, :enable_refresh, :refreshed_by, :refreshed_version, :created_version, :record_count, :optimize_memory
      )

      # Kind of the source (`:worksheet`, `:external`, `:consolidation`, or `:scenario`), or nil.
      attr_reader :source_type #: (Symbol | String)?
      # Name of the sheet of the source range, or nil.
      attr_reader :source_sheet #: String?
      # Source range, without the sheet, or nil for a source with a name.
      attr_reader :source_ref #: String?
      # Name of the table or the defined name that is the source, or nil.
      attr_reader :source_name #: String?
      # The fields of the source, one for each of its columns.
      attr_reader :fields #: Array[Elements::PivotCacheField]
      # The rows of the source as the cache holds them, each with a value for every field, or nil if it holds none.
      attr_reader :records #: Array[Array[untyped]]?
      # Who refreshed the cache last, or nil.
      attr_reader :refreshed_by #: String?
      # Version of the application that refreshed the cache last, or nil.
      attr_reader :refreshed_version #: Integer?
      # Version of the application that created the cache, or nil.
      attr_reader :created_version #: Integer?
      # Number of the records that the file states, or nil.
      attr_reader :record_count #: Integer?

      # @param source_type [Symbol, String, nil] Kind of the source.
      # @param source_sheet [String, nil] Name of the sheet of the source range.
      # @param source_ref [String, nil] Source range, without the sheet.
      # @param source_name [String, nil] Name of the table or the defined name that is the source.
      # @param fields [Array<Elements::PivotCacheField, Hash>, nil] The fields of the source.
      # @param records [Array<Array<Object>>, nil] The rows of the source, each with a value for every field.
      # @param save_data [Boolean, nil] Whether the records are saved in the file.
      # @param enable_refresh [Boolean, nil] Whether the cache can be refreshed.
      # @param refreshed_by [String, nil] Who refreshed the cache last.
      # @param refreshed_version [Integer, nil] Version of the application that refreshed the cache last.
      # @param created_version [Integer, nil] Version of the application that created the cache.
      # @param record_count [Integer, nil] Number of the records.
      # @param optimize_memory [Boolean, nil] Whether the application saves memory for the cache.
      #: (?source_type: (Symbol | String)?, ?source_sheet: String?, ?source_ref: String?, ?source_name: String?, ?fields: Array[Elements::PivotCacheField | Hash[Symbol, untyped]]?, ?records: Array[Array[untyped]]?, ?save_data: bool?, ?enable_refresh: bool?, ?refreshed_by: String?, ?refreshed_version: Integer?, ?created_version: Integer?, ?record_count: Integer?, ?optimize_memory: bool?) -> void
      def initialize(
        source_type: nil, source_sheet: nil, source_ref: nil, source_name: nil, fields: nil, records: nil, save_data: nil, enable_refresh: nil,
        refreshed_by: nil, refreshed_version: nil, created_version: nil, record_count: nil, optimize_memory: nil
      )
        @source_type = Enums.from_xml(:pivot_cache_source_type, source_type)
        @source_sheet = source_sheet
        @source_ref = source_ref
        @source_name = source_name
        @fields = MetadataRecord.parts(PivotCacheField, :fields, fields) || []
        @records = PivotParts.records(records)
        @save_data = PivotParts.flag(save_data, true)
        @enable_refresh = PivotParts.flag(enable_refresh, true)
        @refreshed_by = refreshed_by
        @refreshed_version = refreshed_version
        @created_version = created_version
        @record_count = record_count
        @optimize_memory = PivotParts.flag(optimize_memory, false)
        freeze
      end

      # Returns whether the records are saved in the file (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def save_data?
        !@save_data.equal?(false)
      end

      # Returns whether the cache can be refreshed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def enable_refresh?
        !@enable_refresh.equal?(false)
      end

      # Returns whether the application saves memory for the cache.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def optimize_memory?
        @optimize_memory ? true : false
      end
    end

    # A pivot table of a sheet (<pivotTableDefinition>) with its cache.
    #
    # {#to_h} has the form that +pivot_table+ of a sheet takes, so that a pivot table that was loaded can
    # be written to another workbook. The source is in +cache:+ and the place in +destination:+, and
    # {#with} changes both.
    #
    # @example Read a pivot table
    #   workbook = Xlsxrb.build do |w|
    #     w.sheet("Data") { |s| [["Region", "Sales"], ["East", 10], ["West", 20]].each { |row| s.row(row) } }
    #     w.sheet("Report") { |s| s.pivot_table("Data!A1:B3", row_fields: ["Region"], data_fields: ["Sales"], destination: "A3") }
    #   end
    #   pivot = workbook["Report"].pivot_tables.first
    #   pivot.source_ref             #=> "Data!A1:B3"
    #   pivot.row_fields             #=> [0]
    #   pivot.fields.first.axis      #=> :row
    #   pivot.data_fields.first.name #=> "Sum of Sales"
    #
    # @example Write a pivot table again, with another source and at another place
    #   pivot = Elements::PivotTable.new(source_ref: "Data!A1:B3", field_names: %w[Region Sales], row_fields: [0], data_fields: [1])
    #   moved = pivot.with(source_ref: "Sales!A1:B100", destination: "B3")
    #   Xlsxrb.build { |w| w.sheet("Copy") { |s| s.pivot_table(**moved.to_h) } }
    #
    # @api public
    class PivotTable
      include MetadataRecord

      REMOVED_KEYWORDS = {
        **DslHelpers::REMOVED_PIVOT_KEYWORDS.to_h { |old, name| [old, "use #{name.is_a?(Symbol) ? name.inspect : name}".freeze] },
        **%i[show_row_headers show_column_headers show_row_stripes show_column_stripes].to_h { |flag| [flag, "use style_info: { #{flag}: }".freeze] },
        options: "pass its keys as keywords"
      }.freeze
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :name, :destination, :cache, :fields, :row_fields, :column_fields,
        :page_fields, :data_fields, :style_info, :data_caption, :grand_total_caption, :error_caption,
        :missing_caption, :tag, :page_wrap, :indent, :first_header_row, :first_data_row,
        :first_data_column, :row_page_count, :column_page_count, :created_version, :updated_version, :min_refreshable_version,
        :data_on_rows, :row_grand_totals, :column_grand_totals, :compact, :compact_data, :outline,
        :outline_data, :show_headers, :show_error, :show_missing, :show_multiple_label, :show_data_drop_down,
        :show_drill, :show_data_tips, :show_member_property_tips, :published, :edit_data, :disable_field_list,
        :visual_totals, :print_drill, :enable_drill, :multiple_field_filters, :item_print_titles, :field_print_titles,
        :preserve_formatting, :page_over_then_down, :apply_number_formats, :apply_border_formats, :apply_font_formats, :apply_pattern_formats,
        :apply_alignment_formats, :apply_width_height_formats,
        extra_keywords: %i[source_ref source_name field_names items field_attrs]
      )

      # PivotTable name.
      attr_reader :name #: String?
      # The cell, or the range in a file that Excel saved, where the pivot table is.
      attr_reader :destination #: String?
      # The cache: the source, its fields, and the settings of the cache.
      attr_reader :cache #: Elements::PivotCache?
      # The fields, one for each column of the source.
      attr_reader :fields #: Array[Elements::PivotField]
      # 0-based indexes of the fields on the row axis. -2 stands for the values of several data fields.
      attr_reader :row_fields #: Array[Integer]
      # 0-based indexes of the fields on the column axis. -2 stands for the values of several data fields.
      attr_reader :column_fields #: Array[Integer]
      # Page fields: the fields that filter the pivot table.
      attr_reader :page_fields #: Array[Elements::PivotPageField]
      # Data fields: the fields that are summarized.
      attr_reader :data_fields #: Array[Elements::PivotDataField]
      # The name of the style and the parts of the pivot table that it formats, or nil for a pivot table without a style.
      attr_reader :style_info #: Elements::PivotTableStyleInfo?
      # Label of the data values.
      attr_reader :data_caption #: String?
      # Label of the grand totals, or nil.
      attr_reader :grand_total_caption #: String?
      # Text shown for an error with {#show_error?}, or nil.
      attr_reader :error_caption #: String?
      # Text shown for an empty cell with {#show_missing?}, or nil.
      attr_reader :missing_caption #: String?
      # Text that an application keeps with the pivot table, or nil.
      attr_reader :tag #: String?
      # Number of page fields in a column, or in a row, before the next one starts, or nil.
      attr_reader :page_wrap #: Integer?
      # Indentation of the items in compact form, or nil.
      attr_reader :indent #: Integer?
      # First row of the header, counted from the top of the table.
      attr_reader :first_header_row #: Integer?
      # First row of the data, counted from the top of the table.
      attr_reader :first_data_row #: Integer?
      # First column of the data, counted from the left of the table.
      attr_reader :first_data_column #: Integer?
      # Number of rows that the page fields take, or nil.
      attr_reader :row_page_count #: Integer?
      # Number of columns that the page fields take, or nil.
      attr_reader :column_page_count #: Integer?
      # Version of the application that created the table, or nil.
      attr_reader :created_version #: Integer?
      # Version of the application that updated the table last, or nil.
      attr_reader :updated_version #: Integer?
      # Lowest version of an application that can refresh the table, or nil.
      attr_reader :min_refreshable_version #: Integer?

      # The axis and the data field of each of +fields+ follow from the row, column, page, and data fields.
      # The keywords +source_ref+, +source_name+, +field_names+, +items+, and +field_attrs+ stand for parts of
      # +cache+ and +fields+, as in +pivot_table+ of a sheet, and take precedence over them.
      #
      # @param cache [Elements::PivotCache, Hash, nil] The cache, with the source.
      # @param fields [Array<Elements::PivotField, Hash>, nil] The fields, one for each column of the source.
      # @param row_fields [Array<Integer, String>, nil] Fields on the row axis, by 0-based index or by name.
      # @param column_fields [Array<Integer, String>, nil] Fields on the column axis, by 0-based index or by name.
      # @param page_fields [Array<Elements::PivotPageField, Hash, Integer, String>, nil] Fields that filter the pivot table.
      # @param data_fields [Array<Elements::PivotDataField, Hash, Integer, String>, nil] Fields that are summarized.
      # @param source_ref [String, nil] Source range, with or without its sheet.
      # @param source_name [String, nil] Name of the table that is the source.
      # @param field_names [Array<String>, nil] Names of the fields.
      # @param items [Hash{Integer => Array}, nil] The values of fields, by 0-based index of the field.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil, or a field is named that has no such name.
      # @rbs %a{rbs:test:skip}
      #: (?name: String?, ?destination: String?, ?cache: (Elements::PivotCache | Hash[Symbol, untyped])?, ?fields: Array[Elements::PivotField | Hash[Symbol, untyped]]?, ?row_fields: Array[Integer | String | Symbol]?, ?column_fields: Array[Integer | String | Symbol]?, ?page_fields: Array[Elements::PivotPageField | Hash[Symbol, untyped] | Integer | String | Symbol]?, ?data_fields: Array[Elements::PivotDataField | Hash[Symbol, untyped] | Integer | String | Symbol]?, ?style_info: (Elements::PivotTableStyleInfo | Hash[Symbol, untyped] | String)?, ?data_caption: String?, ?grand_total_caption: String?, ?error_caption: String?, ?missing_caption: String?, ?tag: String?, ?page_wrap: Integer?, ?indent: Integer?, ?first_header_row: Integer?, ?first_data_row: Integer?, ?first_data_column: Integer?, ?row_page_count: Integer?, ?column_page_count: Integer?, ?created_version: Integer?, ?updated_version: Integer?, ?min_refreshable_version: Integer?, ?data_on_rows: bool?, ?row_grand_totals: bool?, ?column_grand_totals: bool?, ?compact: bool?, ?compact_data: bool?, ?outline: bool?, ?outline_data: bool?, ?show_headers: bool?, ?show_error: bool?, ?show_missing: bool?, ?show_multiple_label: bool?, ?show_data_drop_down: bool?, ?show_drill: bool?, ?show_data_tips: bool?, ?show_member_property_tips: bool?, ?published: bool?, ?edit_data: bool?, ?disable_field_list: bool?, ?visual_totals: bool?, ?print_drill: bool?, ?enable_drill: bool?, ?multiple_field_filters: bool?, ?item_print_titles: bool?, ?field_print_titles: bool?, ?preserve_formatting: bool?, ?page_over_then_down: bool?, ?apply_number_formats: bool?, ?apply_border_formats: bool?, ?apply_font_formats: bool?, ?apply_pattern_formats: bool?, ?apply_alignment_formats: bool?, ?apply_width_height_formats: bool?, ?source_ref: (String | Symbol)?, ?source_name: String?, ?field_names: Array[String]?, ?items: Hash[Integer, Array[untyped]?]?, ?field_attrs: (Array[Hash[Symbol, untyped]?] | Hash[Integer, Hash[Symbol, untyped]?])?) -> void
      def initialize(
        name: nil, destination: nil, cache: nil, fields: nil, row_fields: nil, column_fields: nil,
        page_fields: nil, data_fields: nil, style_info: nil, data_caption: nil, grand_total_caption: nil, error_caption: nil,
        missing_caption: nil, tag: nil, page_wrap: nil, indent: nil, first_header_row: nil, first_data_row: nil,
        first_data_column: nil, row_page_count: nil, column_page_count: nil, created_version: nil, updated_version: nil, min_refreshable_version: nil,
        data_on_rows: nil, row_grand_totals: nil, column_grand_totals: nil, compact: nil, compact_data: nil, outline: nil,
        outline_data: nil, show_headers: nil, show_error: nil, show_missing: nil, show_multiple_label: nil, show_data_drop_down: nil,
        show_drill: nil, show_data_tips: nil, show_member_property_tips: nil, published: nil, edit_data: nil, disable_field_list: nil,
        visual_totals: nil, print_drill: nil, enable_drill: nil, multiple_field_filters: nil, item_print_titles: nil, field_print_titles: nil,
        preserve_formatting: nil, page_over_then_down: nil, apply_number_formats: nil, apply_border_formats: nil, apply_font_formats: nil, apply_pattern_formats: nil,
        apply_alignment_formats: nil, apply_width_height_formats: nil, source_ref: nil, source_name: nil, field_names: nil, items: nil,
        field_attrs: nil
      )
        @name = name
        @destination = destination
        @cache = PivotParts.sourced(MetadataRecord.part(PivotCache, :cache, cache), source_ref, source_name, field_names)
        names = field_names()
        @row_fields = PivotParts.indexes(row_fields, names)
        @column_fields = PivotParts.indexes(column_fields, names)
        @page_fields = PivotParts.fields(PivotPageField, :page_fields, page_fields, names)
        @data_fields = PivotParts.fields(PivotDataField, :data_fields, data_fields, names)
        @fields = MetadataRecord.parts(PivotField, :fields, fields) || []
        PivotParts.check_field_options(PivotParts.field_count(self), items, field_attrs) if (items || field_attrs) && !Deprecation.called_from_library?(through: "new")
        @cache, @fields = PivotParts.with_items(self, items, field_attrs) if items || field_attrs
        @fields = PivotParts.placed(self)
        @style_info = DslHelpers.normalize_pivot_table_style(style_info)
        @data_caption = data_caption
        @grand_total_caption = grand_total_caption
        @error_caption = error_caption
        @missing_caption = missing_caption
        @tag = tag
        @page_wrap = page_wrap
        @indent = indent
        @first_header_row = first_header_row
        @first_data_row = first_data_row
        @first_data_column = first_data_column
        @row_page_count = row_page_count
        @column_page_count = column_page_count
        @created_version = created_version
        @updated_version = updated_version
        @min_refreshable_version = min_refreshable_version
        @outline = outline
        @row_grand_totals = PivotParts.flag(row_grand_totals, true)
        @column_grand_totals = PivotParts.flag(column_grand_totals, true)
        @compact = PivotParts.flag(compact, true)
        @compact_data = PivotParts.flag(compact_data, true)
        @show_headers = PivotParts.flag(show_headers, true)
        @show_missing = PivotParts.flag(show_missing, true)
        @show_multiple_label = PivotParts.flag(show_multiple_label, true)
        @show_data_drop_down = PivotParts.flag(show_data_drop_down, true)
        @show_drill = PivotParts.flag(show_drill, true)
        @show_data_tips = PivotParts.flag(show_data_tips, true)
        @show_member_property_tips = PivotParts.flag(show_member_property_tips, true)
        @visual_totals = PivotParts.flag(visual_totals, true)
        @enable_drill = PivotParts.flag(enable_drill, true)
        @multiple_field_filters = PivotParts.flag(multiple_field_filters, true)
        @preserve_formatting = PivotParts.flag(preserve_formatting, true)
        @data_on_rows = PivotParts.flag(data_on_rows, false)
        @outline_data = PivotParts.flag(outline_data, false)
        @show_error = PivotParts.flag(show_error, false)
        @published = PivotParts.flag(published, false)
        @edit_data = PivotParts.flag(edit_data, false)
        @disable_field_list = PivotParts.flag(disable_field_list, false)
        @print_drill = PivotParts.flag(print_drill, false)
        @item_print_titles = PivotParts.flag(item_print_titles, false)
        @field_print_titles = PivotParts.flag(field_print_titles, false)
        @page_over_then_down = PivotParts.flag(page_over_then_down, false)
        @apply_number_formats = PivotParts.flag(apply_number_formats, false)
        @apply_border_formats = PivotParts.flag(apply_border_formats, false)
        @apply_font_formats = PivotParts.flag(apply_font_formats, false)
        @apply_pattern_formats = PivotParts.flag(apply_pattern_formats, false)
        @apply_alignment_formats = PivotParts.flag(apply_alignment_formats, false)
        @apply_width_height_formats = PivotParts.flag(apply_width_height_formats, false)
        freeze
      end

      # Returns the source range with its sheet, as +pivot_table+ takes it, or nil for a source with a name.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def source_ref
        PivotParts.source_ref(@cache) if @cache
      end

      # Returns the names of the fields in the cache, or nil if they are not known.
      #
      # @return [Array<String>, nil]
      # @api public
      #: () -> Array[String]?
      def field_names
        names = @cache&.fields&.map(&:name).freeze #: Array[untyped]?
        names unless names.nil? || names.empty? || names.include?(nil)
      end

      # Returns a new pivot table with the given attributes replaced. What follows from them follows the
      # change: a field that is moved to an axis gets items, and the values of several data fields a place.
      #
      # @param discard_unsupported [Boolean] Whether the change may lose what the file has for this pivot table and the
      #   class does not hold, such as the formats of its cells, which otherwise raises ArgumentError. It discards nothing by
      #   itself: a call that loses nothing returns the same with it.
      # @param changes [Hash{Symbol => Object}] Attribute overrides, as {#initialize} takes them.
      # @return [Elements::PivotTable]
      # @raise [ArgumentError] As for {#initialize}.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (?discard_unsupported: bool, **untyped changes) -> self
      def with(discard_unsupported: false, **changes)
        PivotParts.check_field_options(PivotParts.field_count(self), changes[:items], changes[:field_attrs]) if (changes[:items] || changes[:field_attrs]) && !Deprecation.called_from_library?
        changed = super(**PivotParts.changed(self, changes))
        Ooxml::LostFormats.check!(self, changed, allowed: discard_unsupported) unless Deprecation.called_from_library?
        changed
      rescue NoMethodError, TypeError => e
        raise DslHelpers.given_kind_error(self.class, changes) || e
      end

      # Returns whether several data fields are on the row axis.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data_on_rows?
        @data_on_rows ? true : false
      end

      # Returns whether row grand totals are displayed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def row_grand_totals?
        !@row_grand_totals.equal?(false)
      end

      # Returns whether column grand totals are displayed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def column_grand_totals?
        !@column_grand_totals.equal?(false)
      end

      # Returns whether new fields are in compact form (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def compact?
        !@compact.equal?(false)
      end

      # Returns whether the data is in compact form (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def compact_data?
        !@compact_data.equal?(false)
      end

      # Returns whether new fields are in outline form.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        @outline ? true : false
      end

      # Returns whether the data is in outline form.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline_data?
        @outline_data ? true : false
      end

      # Returns whether the headers of the fields are displayed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_headers?
        !@show_headers.equal?(false)
      end

      # Returns whether {#error_caption} is displayed for an error.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_error?
        @show_error ? true : false
      end

      # Returns whether {#missing_caption} is displayed for an empty cell (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_missing?
        !@show_missing.equal?(false)
      end

      # Returns whether the labels of several data fields are displayed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_multiple_label?
        !@show_multiple_label.equal?(false)
      end

      # Returns whether the data field has a drop-down list (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_data_drop_down?
        !@show_data_drop_down.equal?(false)
      end

      # Returns whether the buttons that expand and collapse are displayed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_drill?
        !@show_drill.equal?(false)
      end

      # Returns whether tooltips are displayed for the data (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_data_tips?
        !@show_data_tips.equal?(false)
      end

      # Returns whether tooltips show the properties of a member (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_member_property_tips?
        !@show_member_property_tips.equal?(false)
      end

      # Returns whether the table is published to a server.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def published?
        @published ? true : false
      end

      # Returns whether the values of the data can be edited.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def edit_data?
        @edit_data ? true : false
      end

      # Returns whether the list of the fields is turned off.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def disable_field_list?
        @disable_field_list ? true : false
      end

      # Returns whether totals leave out filtered items (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def visual_totals?
        !@visual_totals.equal?(false)
      end

      # Returns whether the buttons that expand and collapse are printed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def print_drill?
        @print_drill ? true : false
      end

      # Returns whether the details of a value can be shown (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def enable_drill?
        !@enable_drill.equal?(false)
      end

      # Returns whether a field can have several filters (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def multiple_field_filters?
        !@multiple_field_filters.equal?(false)
      end

      # Returns whether the labels of the items are repeated on every printed page.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def item_print_titles?
        @item_print_titles ? true : false
      end

      # Returns whether the labels of the fields are print titles.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def field_print_titles?
        @field_print_titles ? true : false
      end

      # Returns whether the formatting is kept when the table is refreshed (true unless it is turned off).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def preserve_formatting?
        !@preserve_formatting.equal?(false)
      end

      # Returns whether the page fields are laid out over, then down.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def page_over_then_down?
        @page_over_then_down ? true : false
      end

      # Returns whether the number formats of the automatic format are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_number_formats?
        @apply_number_formats ? true : false
      end

      # Returns whether the borders of the automatic format are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_border_formats?
        @apply_border_formats ? true : false
      end

      # Returns whether the fonts of the automatic format are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_font_formats?
        @apply_font_formats ? true : false
      end

      # Returns whether the patterns of the automatic format are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_pattern_formats?
        @apply_pattern_formats ? true : false
      end

      # Returns whether the alignment of the automatic format is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_alignment_formats?
        @apply_alignment_formats ? true : false
      end

      # Returns whether the widths and heights of the automatic format are applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_width_height_formats?
        @apply_width_height_formats ? true : false
      end
    end
  end
end
