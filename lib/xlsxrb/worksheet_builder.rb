# frozen_string_literal: true

# rbs_inline: enabled

require_relative "dsl_helpers"

module Xlsxrb
  # DSL context for building a single in-memory worksheet in {Xlsxrb.build}.
  #
  # @api public
  class WorksheetBuilder
    # @param name [String] The worksheet name.
    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel limits.
    # @param state [Symbol] Sheet visibility state (:visible, :hidden, or :very_hidden).
    # @param style_log [StyleLog] When the workbook's styles are defined (internal).
    #: (String name, ?strict_excel_mode: bool, ?state: Symbol, ?style_log: StyleLog, ?seen_table_names: Hash[String, bool], ?seen_table_display_names: Hash[String, bool], ?existing_defined_names: Array[untyped]) -> void
    def initialize(name, strict_excel_mode: true, state: :visible, style_log: StyleLog.new, seen_table_names: {}, seen_table_display_names: {}, existing_defined_names: [])
      @name = name
      @style_log = style_log
      @seen_table_names = seen_table_names
      @seen_table_display_names = seen_table_display_names
      @existing_defined_names = existing_defined_names
      @column_style_clocks = {} # { column index => style log clock when its style was set }
      @strict_excel_mode = strict_excel_mode
      @state = state ? state.to_sym : :visible
      @next_row_index = 0
      @rows = []
      @columns = []
      @charts = []
      @styles = {} # { style_name => StyleBuilder }
      @style_index_map = {} # { style_name => xf_index } (populated at build time)
      @hyperlinks = []
      @auto_filter = nil
      @filter_columns = {}
      @sort_state = nil
      @data_validations = []
      @conditional_formats = []
      @tables = []
      @comments = []
      @threaded_comments = []
      @sparkline_groups = []
      @merge_cells_ranges = []
      @merge_index = DslHelpers::MergeRangeIndex.new
      @table_index = DslHelpers::MergeRangeIndex.new
      @freeze_pane = nil
      @split_pane = nil
      @selection = nil
      @page_margins = nil
      @page_setup = {}
      @header_footer = {}
      @print_options = {}
      @sheet_protection = nil
      @images = []
      @shapes = []
      @sheet_properties = {}
      @sheet_view = {}
      @sheet_format = {}
      @row_breaks = []
      @col_breaks = []
      @protected_ranges = []
      @cell_watches = []
      @ignored_errors = []
      @phonetic_properties = nil
      @sheet_calc_pr = nil
      @background_image = nil
      @header_footer_images = []
      @print_area = nil
      @print_titles = nil
      @defined_names = []
      @current_row_outline_level = nil
      @current_row_collapsed = false
      @current_row_hidden = false
      @pending_row_attributes = {}
    end

    # Worksheet name.
    #
    # @return [String]
    # @api public
    attr_reader :name #: String

    # Defined names scoped to this worksheet.
    # @api private
    attr_reader :defined_names #: Array[Hash[Symbol, untyped]]

    # Defines or configures a named cell style.
    #
    # @example Define a bold header style
    #   sheet.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF")
    #
    # @param name [String, Symbol] The name of the style.
    # @param opts [Hash] Style options (e.g. bold: true, fill_color: "FF0000").
    # @yield [style_builder]
    # @yieldparam style_builder [Xlsxrb::StyleBuilder]
    # @return [StyleBuilder]
    #   Using the returned value is deprecated and warns; in version 0.3.0, this method
    #   will return nil. Configure the style with options or in the block.
    # @api public
    #: (String | Symbol name, **untyped opts) ?{ (StyleBuilder) -> void } -> StyleBuilder
    def style(name, **opts)
      style_name = name.to_s
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      @styles[style_name] = style_builder
      @style_log.record(style_name, style_builder)
      ReturnedStyleBuilder.new(style_builder)
    end

    # Appends a row of cells to the worksheet.
    #
    # @example Add a row with values and array styles
    #   sheet.row(["ID", "Name", "Total"], cell_styles: [:header, :header, :header])
    #
    # @example Add a row with a hash of column keys
    #   sheet.row({ "A" => "Invoice", "C" => 12345 })
    #
    # @param values [Array<Object>, Hash{String, Integer => Object}] The cell values.
    # @param cell_styles [String, Symbol, Array<String | Symbol>, Hash, nil] Style names or inline styles to apply to each cell.
    # @param row_style [Integer, Symbol, String, Hash, nil] Row style format or index.
    # @param height [Float, Integer, nil] The row height in points (0 to 409).
    # @param hidden [Boolean] Whether the row is hidden.
    # @param custom_height [Boolean] Whether custom row height is enforced.
    # @param outline_level [Integer, nil] Grouping/outline hierarchy level.
    # @param collapsed [Boolean] Whether the row is collapsed.
    # @return [void]
    # @raise [ArgumentError] If limits are exceeded when strict_excel_mode is enabled.
    # @api public
    #: (Array[untyped] | Hash[untyped, untyped] values, ?cell_styles: untyped, ?row_style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool, ?collapsed: bool, ?outline_level: Integer | nil) -> void
    def row(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil)
      check_open!
      # Most rows give none of these options, so the check is skipped for them.
      options_given = height || hidden || custom_height || collapsed || outline_level
      Elements::AttributeTypes.check!(Elements::Row, { height: height, hidden: hidden, custom_height: custom_height, collapsed: collapsed, outline_level: outline_level }) if options_given
      row_index = @next_row_index
      DslHelpers.validate_row_bounds!(row_index, height, strict_excel_mode: @strict_excel_mode)
      @next_row_index += 1

      pending = @pending_row_attributes.delete(row_index) || {}
      outline_level ||= @current_row_outline_level || pending[:outline_level]
      collapsed = @current_row_collapsed || pending[:collapsed] if !collapsed && (@current_row_collapsed || pending[:collapsed])
      hidden = @current_row_hidden || pending[:hidden] if !hidden && (@current_row_hidden || pending[:hidden])
      height ||= pending[:height]

      values = DslHelpers.normalize_row_values(values)
      cell_styles = DslHelpers.normalize_row_styles(cell_styles)
      # The row is kept as given until the workbook resolves its styles, so it must not
      # change with the caller's arrays. Each array is copied once, when first needed.
      values_copied = false
      styles_copied = false

      # Auto-detect Date / Time for built-in styles
      values.each_with_index do |val, idx|
        cell_style = cell_styles.is_a?(Array) ? cell_styles[idx] : cell_styles

        if val.is_a?(Date) && !val.is_a?(DateTime) && cell_style.nil?
          auto_style = inherited_date_style(row_style, idx)
          unless auto_style
            style("__xlsxrb_date", number_format: "yyyy-mm-dd") unless @styles.key?("__xlsxrb_date")
            auto_style = "__xlsxrb_date"
          end
        elsif val.is_a?(Time) || val.is_a?(DateTime)
          # A value that claims to be a Time without being one, such as
          # ActiveSupport::TimeWithZone, is kept as a Time with the same wall clock.
          unless Time === val || val.is_a?(DateTime) # rubocop:disable Style/CaseEquality
            unless values_copied
              values = values.dup
              values_copied = true
            end
            values[idx] = Ooxml::WorksheetWriter::TimeLike.to_time(val)
          end
          next unless cell_style.nil?

          auto_style = inherited_date_style(row_style, idx)
          unless auto_style
            style("__xlsxrb_time", number_format: "yyyy-mm-dd hh:mm:ss") unless @styles.key?("__xlsxrb_time")
            auto_style = "__xlsxrb_time"
          end
        else
          next
        end
        unless styles_copied
          cell_styles = if cell_styles.nil?
                          []
                        elsif cell_styles.is_a?(Array)
                          cell_styles.dup
                        else
                          Array.new(values.size, cell_styles)
                        end
          styles_copied = true
        end
        cell_styles[idx] = auto_style
      end

      max_len = values.size
      max_len = [max_len, cell_styles.size].max if cell_styles.is_a?(Array)
      # See: https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3
      raise ArgumentError, "Row contains #{max_len} columns, exceeding Excel limit of 16_384 columns" if @strict_excel_mode && max_len > 16_384

      style_lookup = cell_styles.is_a?(Array)
      # Number format codes of the cells' sheet styles, as of this call.
      format_codes = style_lookup ? nil : format_code_of(cell_styles)

      col_index = 0
      while col_index < max_len
        val = col_index < values.size ? values[col_index] : nil
        unless val.nil? || val.is_a?(String) || val.is_a?(Integer) || (val.is_a?(Numeric) && Elements::Cell.valid_number?(val)) || val.is_a?(TrueClass) || val.is_a?(FalseClass) || val.is_a?(Date) || val.is_a?(Time) || val.is_a?(Elements::Formula) || val.is_a?(Elements::RichText) || val.is_a?(Elements::CellError)
          if val.is_a?(Hash)
            raise ArgumentError, "Hash cell values are not supported; pass Xlsxrb.formula(...) or Elements::Formula.new(...) for formulas"
          elsif val.is_a?(Array)
            raise ArgumentError, "Array cell values are not supported; pass Xlsxrb.rich_text(...) or Elements::RichText.new(...) for rich text"
          else
            raise ArgumentError, "Invalid cell value type or value: #{val.class} for value #{val.inspect}"
          end
        end

        # See: https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3
        DslHelpers.check_cell_text_length!(val) if @strict_excel_mode && val.is_a?(String) && val.bytesize > DslHelpers::MAX_CELL_TEXT_LENGTH

        if style_lookup
          style_name = col_index < cell_styles.size ? cell_styles[col_index] : nil
          if style_name.is_a?(Hash)
            inline_name = "__inline_#{style_name.hash}"
            style(inline_name, **style_name) unless @styles.key?(inline_name)
            unless styles_copied
              cell_styles = cell_styles.dup
              styles_copied = true
            end
            cell_styles[col_index] = style_name = inline_name
          end
          format_code = style_name.nil? ? nil : format_code_of(style_name)
          (format_codes ||= [])[col_index] = format_code if format_code
        end
        col_index += 1
      end

      values = values.dup unless values_copied || values.frozen?
      cell_styles = cell_styles.dup if style_lookup && !styles_copied && !cell_styles.frozen?
      @rows << PendingRow.new(row_index, values, cell_styles, format_codes, max_len, height, hidden,
                              custom_height || !height.nil?, collapsed, outline_level, row_style, @style_log.clock)
      nil
    end

    # Appends a row to the worksheet and returns self for chaining.
    #
    # @example
    #   sheet << ["A", 1] << ["B", 2]
    #
    # @param values [Array, Hash] Row cell values.
    # @return [self]
    # @api public
    #: (Array[untyped] | Hash[untyped, untyped] values) -> self
    def <<(values)
      row(values)
      self
    end

    # Advances the row cursor by count without writing empty row elements.
    #
    # @example Skip multiple rows
    #   sheet.skip_rows(3)
    #
    # @param count [Integer] Number of rows to skip (must be >= 1).
    # @return [void]
    # @api public
    #: (?Integer count) -> void
    def skip_rows(count = 1)
      check_open!
      raise ArgumentError, "count must be positive: #{count.inspect}" if !count.is_a?(Integer) || count < 1

      @next_row_index += count
      nil
    end

    # Sets column formatting and properties for one or multiple columns.
    #
    # @example Set width for column A
    #   sheet.column("A", width: 20.0)
    #
    # @example Set width for a range of columns
    #   sheet.column("A".."D", width: 15.0)
    #
    # @param index [Integer, String, Range, Array] Column index (0-based), letter ("A"), or range ("A".."D").
    # @param width [Float, Integer, nil] Column width in character units (0 to 255).
    # @param collapsed [Boolean] Whether the column is collapsed.
    # @param style [Integer, Symbol, String, nil] Column style format or index.
    # @return [void]
    # @raise [ArgumentError] If width exceeds 255 in strict mode.
    # @api public
    #: (Integer | String | Symbol | Range[Integer | String | Symbol] | Array[Integer | String | Symbol] index, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool, ?outline_level: Integer | nil, ?collapsed: bool, ?style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?best_fit: bool) -> void
    def column(index, width: nil, hidden: false, custom_width: false, outline_level: nil, collapsed: false, style: nil, best_fit: false)
      Elements::AttributeTypes.check!(Elements::Column, { width: width, hidden: hidden, custom_width: custom_width, outline_level: outline_level, collapsed: collapsed, best_fit: best_fit })
      raise ArgumentError, "Column width #{width} must be between 0 and 255 characters (Excel limitation)" if @strict_excel_mode && width && (width.negative? || width > 255)

      DslHelpers.normalize_column_indices(index).each do |idx|
        @column_style_clocks[idx] = @style_log.clock unless style.nil?
        norm_width = width&.to_f
        existing_idx = @columns.find_index { |c| c.index == idx }
        if existing_idx
          prev = @columns[existing_idx]
          new_width = norm_width.nil? ? prev.width : norm_width
          new_custom_width = (custom_width || !width.nil?) || prev.custom_width?
          new_hidden = hidden || prev.hidden?
          new_outline = outline_level.nil? ? prev.outline_level : outline_level
          new_style = style.nil? ? prev.style_index : style
          unmapped = prev.unmapped_data ? prev.unmapped_data.dup : {}
          new_collapsed = collapsed || prev.collapsed? || (prev.unmapped_data&.[](:collapsed) ? true : false)
          new_best_fit = best_fit || prev.best_fit? || (prev.unmapped_data&.[](:best_fit) ? true : false)
          unmapped[:collapsed] = true if new_collapsed
          unmapped[:best_fit] = true if new_best_fit
          @columns[existing_idx] = Elements::Column.new(
            index: idx,
            width: new_width,
            hidden: new_hidden,
            custom_width: new_custom_width,
            outline_level: new_outline,
            style_index: new_style,
            best_fit: new_best_fit,
            collapsed: new_collapsed,
            unmapped_data: unmapped
          )
        else
          unmapped = {}
          unmapped[:collapsed] = true if collapsed
          unmapped[:best_fit] = true if best_fit
          @columns << Elements::Column.new(
            index: idx,
            width: norm_width,
            hidden: hidden,
            custom_width: custom_width || !width.nil?,
            outline_level: outline_level,
            style_index: style,
            best_fit: best_fit ? true : false,
            collapsed: collapsed ? true : false,
            unmapped_data: unmapped
          )
        end
      end
      @columns.sort_by!(&:index)
      nil
    end

    # Returns column configurations defined for this worksheet.
    #
    # @return [Array<Elements::Column>]
    # @api public
    #: () -> Array[Elements::Column]
    def columns
      @columns.map { |c| c.is_a?(Elements::Column) ? c : Elements::Column.new(**c) }
    end

    # Groups multiple columns together with outline hierarchy.
    #
    # @example Group columns B through D
    #   sheet.group_columns("B".."D", level: 1)
    #
    # @example Group columns 1 through 3 and collapse
    #   sheet.group_columns(1..3, level: 1, collapsed: true)
    #
    # @param index [Integer, String, Range, Array] Column index (0-based), letter, range, or array.
    # @param level [Integer] Grouping outline level (1 to 7).
    # @param collapsed [Boolean] Whether the group is collapsed.
    # @param hidden [Boolean] Whether the columns are hidden.
    # @param width [Float, Integer, nil] Optional column width.
    # @param style [Integer, Symbol, String, nil] Optional column style.
    # @return [void]
    # @api public
    #: (Integer | String | Range[Integer | String] | Array[Integer | String] index, ?level: Integer, ?collapsed: bool, ?hidden: bool, ?width: Float | Integer | nil, ?style: untyped) -> void
    def group_columns(index, level: 1, collapsed: false, hidden: false, width: nil, style: nil)
      column(index, outline_level: level, collapsed: collapsed, hidden: hidden, width: width, style: style)
    end

    # Groups multiple rows with outline hierarchy, either by range or with a block.
    #
    # @example Group rows with a block
    #   sheet.group_rows(level: 1, collapsed: true) do
    #     sheet.row(["Subtotal Item 1"])
    #     sheet.row(["Subtotal Item 2"])
    #   end
    #
    # @example Group rows by 0-based range
    #   sheet.group_rows(1..3, level: 1, collapsed: true)
    #
    # @param rows [Range, Array, Integer, nil] 0-based row index or range.
    # @param level [Integer] Grouping outline level (1 to 7).
    # @param collapsed [Boolean] Whether the group is collapsed.
    # @param hidden [Boolean] Whether the rows are hidden.
    # @yield Optional block executed with active group outline settings.
    # @return [void]
    # @api public
    #: (?untyped rows, ?level: Integer, ?collapsed: bool, ?hidden: bool) ?{ (self) -> void } -> void
    def group_rows(rows = nil, level: 1, collapsed: false, hidden: false)
      Elements::AttributeTypes.check!(Elements::Row, { outline_level: level, collapsed: collapsed, hidden: hidden })
      if block_given?
        prev_level = @current_row_outline_level
        prev_collapsed = @current_row_collapsed
        prev_hidden = @current_row_hidden
        @current_row_outline_level = level
        @current_row_collapsed = collapsed
        @current_row_hidden = hidden
        begin
          yield(self)
        ensure
          @current_row_outline_level = prev_level
          @current_row_collapsed = prev_collapsed
          @current_row_hidden = prev_hidden
        end
      elsif rows
        row_indices = case rows
                      when Range then rows.to_a
                      when Array then rows
                      else [rows.to_i]
                      end
        check_open!
        row_indices.each do |idx|
          existing_row = @rows.find { |r| r.index == idx }
          if existing_row
            existing_idx = @rows.index(existing_row)
            @rows[existing_idx] = existing_row.with_outline(
              hidden: hidden || existing_row.hidden,
              collapsed: collapsed || existing_row.collapsed,
              outline_level: level
            )
          else
            @pending_row_attributes[idx] = { outline_level: level, collapsed: collapsed, hidden: hidden }
          end
        end
      end
      nil
    end

    # Configures or queries worksheet-level outline and grouping view properties.
    #
    # When called with no arguments, returns the outline properties Hash.
    # When called with arguments, updates outline properties and returns nil.
    #
    # @example Show summary row below detail rows
    #   sheet.outline_properties(summary_below: true, summary_right: true)
    #
    # @param summary_below [Boolean, nil] Flag indicating if summary rows appear below detail rows.
    # @param summary_right [Boolean, nil] Flag indicating if summary columns appear to the right of detail columns.
    # @param show_outline_symbols [Boolean, nil] Flag indicating whether outline symbols are visible.
    # @param apply_styles [Boolean, nil] Flag indicating whether automatic styles apply to outlines.
    # @param opts [Hash] Additional options.
    # @return [Hash<Symbol, untyped>, void]
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?, ?apply_styles: bool?, **untyped opts) -> void
    def outline_properties(summary_below: nil, summary_right: nil, show_outline_symbols: nil, apply_styles: nil, **opts)
      return (@sheet_properties[:outline_properties] || {}).merge(@sheet_properties.slice(:summary_below, :summary_right, :show_outline_symbols, :apply_styles)) if summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      props = (@sheet_properties[:outline_properties] || {}).dup
      props[:summary_below] = summary_below unless summary_below.nil?
      props[:summary_right] = summary_right unless summary_right.nil?
      props[:show_outline_symbols] = show_outline_symbols unless show_outline_symbols.nil?
      props[:apply_styles] = apply_styles unless apply_styles.nil?
      props.merge!(validated)
      @sheet_properties[:outline_properties] = props
      @sheet_properties[:summary_below] = props[:summary_below] unless props[:summary_below].nil?
      @sheet_properties[:summary_right] = props[:summary_right] unless props[:summary_right].nil?
      nil
    end

    # Sets worksheet outline and grouping view properties.
    #
    # @param opts [Hash] Outline properties.
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> void
    def outline_properties=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      outline_properties(**validated)
      nil
    end

    # Adds a chart to the worksheet.
    #
    # @param type [Symbol, nil] Optional chart type (e.g. :bar, :line).
    # @param options [Hash] Chart configuration options.
    # @yield [builder]
    # @yieldparam builder [Xlsxrb::ChartBuilder]
    # @return [void]
    # @api public
    #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> void
    def chart(type = nil, **options)
      type = Elements::Enums.normalize_input!(:chart_type, type, name: :type) unless type.nil?
      options = options.empty? ? {} : DslHelpers.validate_chart_options!(DslHelpers.validate_allowed_keywords(options, allowed: DslHelpers::CHART_KEYS, context: "chart"))
      options = options.merge(type: type) if type
      if block_given?
        builder = ChartBuilder.new
        builder.type = type if type
        yield builder
        options = DslHelpers.validate_chart_options!(builder.options.merge(options))
      end
      options = { from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0 }.merge(options)
      DslHelpers.validate_drawing_anchor!(
        from_column: options.fetch(:from_column, 0), from_row: options.fetch(:from_row, 0),
        to_column: options[:to_column], to_row: options[:to_row],
        from_column_offset: options[:from_column_offset], from_row_offset: options[:from_row_offset],
        to_column_offset: options[:to_column_offset], to_row_offset: options[:to_row_offset],
        context: "chart"
      )
      @charts << options
      nil
    end

    # Adds a hyperlink to a cell.
    #
    # @param cell [String, Integer] Cell coordinate (e.g. "A1").
    # @param url [String, nil] Target external URL.
    # @param display [String, nil] Optional display text.
    # @param tooltip [String, nil] Optional hover tooltip text.
    # @param location [String, nil] Optional internal sheet location (e.g. "Sheet2!A1").
    # @return [void]
    # @api public
    #: (String cell, ?(String | Elements::Hyperlink)? url, ?display: String?, ?tooltip: String?, ?location: String?) -> void
    def hyperlink(cell, url = nil, display: nil, tooltip: nil, location: nil)
      DslHelpers.validate_cell_range!(cell, context: "hyperlink")
      if url.is_a?(Elements::Hyperlink)
        eff_url = url.url
        eff_location = url.location || location
        DslHelpers.validate_hyperlink_target!(eff_url, eff_location)
        link = { cell: cell }
        link[:url] = eff_url if eff_url
        link[:display] = url.display || display if url.display || display
        link[:tooltip] = url.tooltip || tooltip if url.tooltip || tooltip
        link[:location] = eff_location if eff_location
        @hyperlinks << link
        return
      end
      DslHelpers.validate_hyperlink_target!(url, location)
      link = { cell: cell }
      link[:url] = url if url
      link[:display] = display if display
      link[:tooltip] = tooltip if tooltip
      link[:location] = location if location
      @hyperlinks << link
      nil
    end

    # Returns the auto-filter range for the worksheet, or nil if none.
    #
    # @return [String, nil]
    # @api public
    attr_reader :auto_filter #: String?

    # Sets the auto-filter range for the worksheet.
    #
    # @param range [String, nil] Cell range (e.g. "A1:E100").
    # @return [String, nil]
    # @api public
    #: (String? range) -> String?
    def auto_filter=(range)
      @auto_filter = range.nil? ? nil : DslHelpers.validate_cell_range!(range, context: "auto_filter")
    end

    # Configures filtering rules on a specific column of an auto-filter.
    #
    # @param col_id [Integer, String, Symbol] 0-based column index relative to filter range or column letter ("A", :B).
    # @param filter [Hash] Filter criteria (e.g. values, custom filters).
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col_id, (Hash[untyped, untyped] | Array[untyped]) filter) -> void
    def filter_column(col_id, filter)
      col_id = Elements::Cell._column_index(col_id) if col_id.is_a?(String) || col_id.is_a?(Symbol)
      @filter_columns[col_id] = filter
      nil
    end

    # Configures or queries column sort state for the sheet.
    #
    # When called with no arguments, returns the {Elements::SortState} value object.
    # When called with arguments, updates sort state and returns nil.
    #
    # @param ref [String, nil] The sorted range.
    # @param sort_conditions [Array<Hash>, nil] List of sort condition definitions.
    # @param case_sensitive [Boolean] Whether sorting is case sensitive.
    # @param sort_method [Symbol, nil] Sort method (:stroke, :pin_yin, :none).
    # @param opts [Hash] Additional sort state options.
    # @return [Elements::SortState, nil, void]
    # @api public
    #: () -> Elements::SortState?
    #: (?String? ref, ?Array[Hash[untyped, untyped]]? sort_conditions, ?case_sensitive: bool, ?sort_method: Symbol?, **untyped opts) -> void
    def sort_state(ref = nil, sort_conditions = nil, case_sensitive: false, sort_method: nil, **opts)
      if ref.nil? && sort_conditions.nil?
        DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState") unless opts.empty?
        return @sort_state ? Elements::SortState.new(**@sort_state) : nil
      end

      validated = DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState")
      DslHelpers.validate_sort_state_refs!(ref || validated[:ref], sort_conditions || validated[:sort_conditions] || validated[:conditions])
      entry = { ref: ref, sort_conditions: sort_conditions }
      entry[:case_sensitive] = true if case_sensitive
      entry[:sort_method] = Elements::Enums.normalize_input!(:sort_method, sort_method, name: :sort_method) if sort_method
      DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
      merged = entry.merge(validated)
      merged.delete(:case_sensitive) unless merged[:case_sensitive]
      @sort_state = merged
      nil
    end

    # Sets column sort state for the sheet.
    #
    # @param opts [Elements::SortState, Hash, nil] Sort state options.
    # @return [void]
    # @api public
    #: (Elements::SortState | Hash[Symbol, untyped] | nil opts) -> void
    def sort_state=(opts)
      if opts.nil?
        @sort_state = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState")
        DslHelpers.validate_sort_state_refs!(validated[:ref], validated[:sort_conditions] || validated[:conditions])
        DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
        validated.delete(:case_sensitive) unless validated[:case_sensitive]
        @sort_state = validated
      end
      nil
    end

    # Adds a data validation rule to a cell, range, or coordinates.
    #
    # @param sqref [String, nil] Target cell or range reference (e.g. "B2:B100").
    # @param opts [Hash] Validation configuration (e.g. type: :list, formula1: '"Option1,Option2"', or coordinate options `columns:`, `rows:`, `except_rows:`, `list:`).
    # @yield [data_validation_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?String? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> void
    def data_validation(sqref = nil, **opts, &)
      normalized_list = DslHelpers.normalize_data_validation(sqref, **opts, &)
      @data_validations.concat(normalized_list)
      nil
    end

    # Adds a conditional formatting rule to a cell range.
    # Supports block configuration via {ConditionalFormatBuilder} and coordinate targeting (:columns, :rows).
    #
    # @param sqref [String, nil] Target cell range reference (e.g. "C2:C50").
    # @param opts [Hash] Rule options (e.g. type: :cellIs, operator: :greaterThan, formula: "100").
    # @option opts [Hash] :dxf Hierarchical differential format specification (e.g. `dxf: { font: { bold: false }, fill: { pattern: "none" } }`).
    # @option opts [Integer] :format_id Pre-registered differential format index (dxfId).
    # @yield [conditional_format_builder] Optional block for configuration.
    # @return [void]
    # @api public
    #: (?String? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> void
    def conditional_format(sqref = nil, **opts, &)
      normalized_list = DslHelpers.normalize_conditional_format(sqref, **opts, &)
      @conditional_formats.concat(normalized_list)
      nil
    end

    # Adds an Excel Table (ListObject) to the sheet.
    #
    # @param ref [String, nil] The table range (e.g. "A1:D20").
    # @param columns [Array<String>, nil] Column header names.
    # @param name [String, nil] Table name identifier.
    # @param display_name [String, nil] Table display name.
    # @param style [String, nil] Built-in table style name (e.g. "TableStyleMedium2").
    # @param opts [Hash] Additional table properties.
    # @yield [table_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?String? ref, ?columns: Array[String | Hash[Symbol, untyped]]?, ?name: String?, ?display_name: String?, ?style: String?, **untyped opts) ?{ (TableBuilder) -> void } -> void
    def table(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts)
      opts = opts.dup
      if block_given?
        builder = TableBuilder.new(ref, columns: columns, name: name, display_name: display_name, style: style, **opts)
        yield builder
        opts = builder.to_h
        ref = opts.delete(:ref) || ref
        columns = opts.delete(:columns) || columns
        name = opts.delete(:name) || name
        display_name = opts.delete(:display_name) || display_name
        style = opts.delete(:style) || style
      end
      raise ArgumentError, "table ref must be provided" unless ref
      raise ArgumentError, "table columns must be provided" if columns.nil?

      tbl = DslHelpers.normalize_table_options(ref, columns: columns, name: name, display_name: display_name, style: style, **opts)
      if @strict_excel_mode
        DslHelpers.validate_table_name!(tbl[:name], context: "table name") unless tbl[:name].nil?
        DslHelpers.validate_table_name!(tbl[:display_name], context: "table display_name") unless tbl[:display_name].nil?
        DslHelpers.validate_table_column_count!(tbl[:ref], tbl[:columns])
        DslHelpers.validate_table_columns!(tbl[:columns])
        if (bounds = DslHelpers.parse_merge_bounds(tbl[:ref]))
          if (prev_tbl = @table_index.find_overlap(bounds))
            raise ArgumentError, "Overlapping table ranges: #{prev_tbl} and #{tbl[:ref]}"
          end
          if (hit_merge = @merge_index.find_overlap(bounds))
            raise ArgumentError, "Table range #{tbl[:ref]} overlaps merged cell range #{hit_merge}"
          end

          @table_index.add(tbl[:ref], bounds)
        end
        DslHelpers.register_table_names!(tbl, @seen_table_names, @seen_table_display_names)
      end
      @tables << tbl
      nil
    end

    # Adds a Pivot Table to the sheet.
    #
    # @param source_ref [String] Source data range (e.g. "DataSheet!A1:D100").
    # @param row_fields [Array<Integer, String>] Field names or indices for row headers.
    # @param data_fields [Array<Hash>] Data aggregation fields.
    # @param column_fields [Array<String, Integer>, nil] Field names or indices for columns.
    # @param ref [String, nil] Target cell for pivot table top-left corner (e.g. "E1").
    # @param name [String, nil] Pivot table name.
    # @param field_names [Array<String>, nil] Custom field display names.
    # @param items [Hash{Integer => Array}, nil] Items of each field, by 0-based field index.
    # @return [void]
    # @api public
    #: (String source_ref, row_fields: Array[String | Integer], data_fields: Array[String | Hash[Symbol, untyped]], ?column_fields: Array[String | Integer]?, ?ref: String?, ?name: String?, ?field_names: Array[String]?, ?items: Hash[Integer, Array[untyped]]?, **untyped opts) -> void
    def pivot_table(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts)
      entry = DslHelpers.normalize_pivot_table_options(
        source_ref,
        row_fields: row_fields, data_fields: data_fields, column_fields: column_fields,
        ref: ref, name: name, field_names: field_names, items: items, **opts
      )
      @pivot_tables ||= []
      @pivot_tables << entry
    end

    # Adds a cell comment / note.
    #
    # @param cell [String] Cell reference (e.g. "B2").
    # @param text [String] The comment text.
    # @param author [String] Author name.
    # @param visible [Boolean] Whether the comment is always shown instead of on hover.
    # @param from_column [Integer, nil] Starting column index of the comment box (0-based).
    # @param from_column_offset [Integer, nil] Starting column offset in pixels.
    # @param from_row [Integer, nil] Starting row index of the comment box (0-based).
    # @param from_row_offset [Integer, nil] Starting row offset in pixels.
    # @param to_column [Integer, nil] Ending column index of the comment box (0-based).
    # @param to_column_offset [Integer, nil] Ending column offset in pixels.
    # @param to_row [Integer, nil] Ending row index of the comment box (0-based).
    # @param to_row_offset [Integer, nil] Ending row offset in pixels.
    # @return [void]
    # @api public
    #: (String cell, String text, ?author: ::String, ?visible: bool, ?from_column: Integer?, ?from_column_offset: Integer?, ?from_row: Integer?, ?from_row_offset: Integer?, ?to_column: Integer?, ?to_column_offset: Integer?, ?to_row: Integer?, ?to_row_offset: Integer?) -> void
    def comment(cell, text, author: "Author", visible: false,
                from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
      DslHelpers.validate_cell_ref!(cell, context: "comment")
      if [from_column, from_column_offset, from_row, from_row_offset, to_column, to_column_offset, to_row, to_row_offset].any? { |v| !v.nil? }
        DslHelpers.validate_drawing_anchor!(
          from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
          from_column_offset: from_column_offset, from_row_offset: from_row_offset,
          to_column_offset: to_column_offset, to_row_offset: to_row_offset,
          context: "comment"
        )
      end
      cm = Elements::Comment.new(
        ref: cell,
        text: text.to_s,
        author: author.to_s,
        visible: visible ? true : false,
        from_column: from_column,
        from_column_offset: from_column_offset,
        from_row: from_row,
        from_row_offset: from_row_offset,
        to_column: to_column,
        to_column_offset: to_column_offset,
        to_row: to_row,
        to_row_offset: to_row_offset
      )
      @comments << cm
      nil
    end

    # Adds a threaded comment to a cell.
    #
    # @param cell [String] Cell reference (e.g. "B2").
    # @param text [String] The comment text.
    # @param author [String] Author display name.
    # @param created_at [String, Time, nil] Optional ISO 8601 timestamp.
    # @param id [String, nil] Optional GUID for this comment.
    # @param parent_id [String, nil] Optional parent comment GUID for replies.
    # @param resolved [Boolean, nil] Optional resolved flag.
    # @param author_id [String, nil] Optional author/user ID.
    # @param provider_id [String, nil] Optional provider ID.
    # @return [void]
    # @api public
    #: (String cell, String text, ?author: untyped, ?created_at: untyped, ?id: String?, ?parent_id: String?, ?resolved: bool?, ?author_id: String?, ?provider_id: String?) -> void
    def threaded_comment(cell, text, author: "Author", created_at: nil, id: nil, parent_id: nil, resolved: false, author_id: nil, provider_id: nil)
      ref_str = DslHelpers.validate_cell_ref!(cell, context: "threaded_comment")
      formatted_ts = case created_at
                     when nil then Time.now.utc.strftime("%Y-%m-%dT%H:%M:%SZ")
                     when Time then created_at.getutc.strftime("%Y-%m-%dT%H:%M:%SZ")
                     else created_at
                     end
      entry = {
        ref: ref_str,
        text: text,
        author: author,
        created_at: formatted_ts,
        id: id || "{#{SecureRandom.uuid.upcase}}",
        parent_id: parent_id,
        resolved: (true if resolved),
        author_id: author_id || "AD:#{author}",
        provider_id: provider_id || "AD"
      }.compact
      @threaded_comments << entry
      nil
    end

    # Adds a sparkline group to the sheet.
    #
    # @param sparklines [Array<Hash>] List of { data_ref:, location_ref: } items.
    # @param type [Symbol, nil] :line (default), :column, or :stacked.
    # @param opts [Hash] Color and formatting options.
    # @return [void]
    # @api public
    #: (sparklines: Array[String | Hash[Symbol, untyped]], ?type: Symbol?, **untyped opts) -> void
    def sparkline_group(sparklines:, type: nil, **opts)
      validated = DslHelpers.normalize_sparkline_colors!(
        DslHelpers.validate_enum_fields!(
          DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SPARKLINE_GROUP_KEYS, context: "Xlsxrb::Elements::SparklineGroup"),
          DslHelpers::SPARKLINE_GROUP_ENUMS
        )
      )
      DslHelpers.validate_sparkline_refs!(sparklines)
      group = { sparklines: sparklines }
      group[:type] = Elements::Enums.normalize_input!(:sparkline_type, type, name: :type) unless type.nil?
      group.merge!(validated)
      @sparkline_groups << group
      nil
    end

    # Merges a range of cells into a single cell.
    #
    # @example Merge with string range
    #   sheet.merge("A1:C1")
    #
    # @param range [String] Cell range (e.g. "A1:B2").
    # @return [void]
    # @api public
    #: (String range) -> void
    def merge(range)
      canonical = DslHelpers.normalize_merge_range(range, strict_excel_mode: @strict_excel_mode)
      if @strict_excel_mode
        bounds = DslHelpers.parse_merge_bounds(canonical)
        if bounds && (hit_tbl = @table_index.find_overlap(bounds))
          raise ArgumentError, "Merged cell range #{canonical} overlaps table range #{hit_tbl}"
        end

        @merge_index.check_and_add!(canonical, bounds)
        @merge_cells_ranges << canonical
      else
        @merge_cells_ranges << canonical unless @merge_cells_ranges.include?(canonical)
      end
      nil
    end

    # Configures or queries freeze panes (<pane state="frozen">).
    #
    # When called with no arguments, returns the {Elements::FreezePane} value object or nil.
    # When called with arguments, configures the freeze pane and returns nil.
    #
    # @param row [Integer, nil] Number of rows to freeze from top (0-based split position).
    # @param column [Integer, String, nil] Number of columns to freeze from left (0-based or letter).
    # @param top_left_cell [String, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [Symbol, nil] Active pane identifier (:bottom_right, :top_right, :bottom_left, :top_left).
    # @return [Elements::FreezePane, nil, void]
    # @api public
    #: () -> Elements::FreezePane?
    #: (?row: Integer | nil, ?column: (Integer | String)?, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
    def freeze_pane(row: nil, column: nil, top_left_cell: nil, active_pane: nil)
      if row.nil? && column.nil? && top_left_cell.nil? && active_pane.nil?
        return @freeze_pane ? Elements::FreezePane.new(**@freeze_pane) : nil
      end

      DslHelpers.validate_cell_ref!(top_left_cell, context: "freeze_pane top_left_cell") unless top_left_cell.nil?
      r = row || 0
      c = column ? Elements::Cell._column_index(column) : 0
      default_top_left = "#{Elements::Cell._column_letter(c)}#{r + 1}"
      default_active = if c.positive? && r.positive?
                         :bottom_right
                       elsif c.positive?
                         :top_right
                       else
                         :bottom_left
                       end
      entry = {
        row: r,
        column: c,
        top_left_cell: top_left_cell || default_top_left,
        active_pane: active_pane ? Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) : default_active
      }
      @freeze_pane = entry
      nil
    end

    # Sets or clears freeze pane configuration.
    #
    # @param opts [Elements::FreezePane, Hash, nil] Freeze pane options.
    # @return [void]
    # @api public
    #: (Elements::FreezePane | Hash[Symbol, untyped] | nil opts) -> void
    def freeze_pane=(opts)
      if opts.nil?
        @freeze_pane = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        DslHelpers.validate_enum_fields!(h, DslHelpers::PANE_ENUMS)
        c = h[:column] || h[:col]
        c = c ? Elements::Cell._column_index(c) : 0
        r = h[:row] || 0
        default_top_left = "#{Elements::Cell._column_letter(c)}#{r + 1}"
        default_active = if c.positive? && r.positive?
                           :bottom_right
                         elsif c.positive?
                           :top_right
                         else
                           :bottom_left
                         end
        @freeze_pane = {
          row: r,
          column: c,
          top_left_cell: h[:top_left_cell] || default_top_left,
          active_pane: h[:active_pane] || default_active
        }
      end
      nil
    end

    # Splits window panes without freezing or queries split pane settings (<pane>).
    #
    # When called with no arguments, returns the {Elements::SplitPane} value object or nil.
    # When called with arguments, configures the split pane and returns nil.
    #
    # @param x_split [Integer, nil] Horizontal split offset in points.
    # @param y_split [Integer, nil] Vertical split offset in points.
    # @param top_left_cell [String, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [Symbol, nil] Active pane identifier (:bottom_right, :top_right, :bottom_left, :top_left).
    # @return [Elements::SplitPane, nil, void]
    # @api public
    #: () -> Elements::SplitPane?
    #: (?x_split: Integer | nil, ?y_split: Integer | nil, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
    def split_pane(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil)
      if x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
        return @split_pane ? Elements::SplitPane.new(**@split_pane) : nil
      end

      DslHelpers.validate_cell_ref!(top_left_cell, context: "split_pane top_left_cell") unless top_left_cell.nil?
      entry = { x_split: x_split || 0, y_split: y_split || 0, top_left_cell: top_left_cell, state: :split }
      entry[:active_pane] = Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) if active_pane
      @split_pane = entry
      nil
    end

    # Sets or clears split pane configuration.
    #
    # @param opts [Elements::SplitPane, Hash, nil] Split pane options.
    # @return [void]
    # @api public
    #: (Elements::SplitPane | Hash[Symbol, untyped] | nil opts) -> void
    def split_pane=(opts)
      if opts.nil?
        @split_pane = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        DslHelpers.validate_enum_fields!(h, DslHelpers::PANE_ENUMS)
        DslHelpers.validate_cell_ref!(h[:top_left_cell], context: "split_pane top_left_cell") unless h[:top_left_cell].nil?
        entry = { x_split: h[:x_split] || 0, y_split: h[:y_split] || 0, top_left_cell: h[:top_left_cell], state: h[:state] || :split }
        entry[:active_pane] = h[:active_pane] if h[:active_pane]
        @split_pane = entry
      end
      nil
    end

    # Configures or queries the active cell and selection area (<selection>).
    #
    # When called with no arguments, returns the selection ({Elements::Selection}, Array, or nil).
    # When called with arguments, updates the selection and returns nil.
    #
    # @param active_cell [String, nil] Active cell reference (e.g. "A1") or range (e.g. "A1:D10").
    # @param sqref [String, nil] Selected range reference (e.g. "A1:D10").
    # @param pane [Symbol, nil] Target pane (:top_left, :top_right, :bottom_left, :bottom_right).
    # @return [Elements::Selection, Array<Elements::Selection>, nil, void]
    # @api public
    #: () -> (Elements::Selection | Array[Elements::Selection])?
    #: (?String? active_cell, ?sqref: String?, ?pane: Symbol?) -> void
    def selection(active_cell = nil, sqref: nil, pane: nil)
      if active_cell.nil? && sqref.nil? && pane.nil?
        return nil if @selection.nil?
        return @selection.map { |s| Elements::Selection.new(**s) } if @selection.is_a?(Array)

        return Elements::Selection.new(**@selection)
      end

      if sqref.nil? && active_cell.is_a?(String) && active_cell.include?(":")
        sqref = active_cell
        active_cell = sqref.split(":").first
      else
        sqref ||= active_cell
      end
      DslHelpers.validate_selection_refs!(active_cell, sqref)
      sel = { active_cell: active_cell, sqref: sqref }
      sel[:pane] = Elements::Enums.normalize_input!(:pane, pane, name: :pane) if pane
      @selection = sel
      nil
    end

    # Sets or clears the selection configuration.
    #
    # @param opts [Elements::Selection, Array<Elements::Selection, Hash>, Hash, nil]
    # @return [void]
    # @api public
    #: (Elements::Selection | Array[Elements::Selection | Hash[Symbol, untyped]] | Hash[Symbol, untyped] | nil opts) -> void
    def selection=(opts)
      @selection = if opts.nil?
                     nil
                   elsif opts.is_a?(Array)
                     opts.map do |o|
                       h = o.respond_to?(:to_h) ? o.to_h : o
                       DslHelpers.validate_enum_fields!(h, { pane: :pane })
                     end
                   else
                     h = opts.respond_to?(:to_h) ? opts.to_h : opts
                     DslHelpers.validate_enum_fields!(h, { pane: :pane })
                   end
      nil
    end

    # Configures or queries page margins in inches for printing (<pageMargins>).
    #
    # When called with no arguments, returns the {Elements::PageMargins} value object or nil.
    # When called with arguments, configures page margins and returns nil.
    #
    # @param left [Float, Integer, nil] Left margin in inches (0 or more).
    # @param right [Float, Integer, nil] Right margin in inches (0 or more).
    # @param top [Float, Integer, nil] Top margin in inches (0 or more).
    # @param bottom [Float, Integer, nil] Bottom margin in inches (0 or more).
    # @param header [Float, Integer, nil] Header margin in inches (0 or more).
    # @param footer [Float, Integer, nil] Footer margin in inches (0 or more).
    # @return [Elements::PageMargins, nil, void]
    # @api public
    #: () -> Elements::PageMargins?
    #: (?left: (Float | Integer)?, ?right: (Float | Integer)?, ?top: (Float | Integer)?, ?bottom: (Float | Integer)?, ?header: (Float | Integer)?, ?footer: (Float | Integer)?) -> void
    def page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      if left.nil? && right.nil? && top.nil? && bottom.nil? && header.nil? && footer.nil?
        return @page_margins ? Elements::PageMargins.new(**@page_margins) : nil
      end

      @page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(
        DslHelpers.normalize_page_margins(
          left: left, right: right, top: top, bottom: bottom, header: header, footer: footer
        )
      )
      nil
    end

    # Sets or clears page margins configuration.
    #
    # @param opts [Hash, Elements::PageMargins, nil]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageMargins | nil opts) -> void
    def page_margins=(opts)
      if opts.nil?
        @page_margins = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        @page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(DslHelpers.normalize_page_margins(**h))
      end
      nil
    end

    # Configures or queries page setup configuration (<pageSetup>).
    #
    # When called with no arguments, returns the {Elements::PageSetup} value object.
    # When called with keyword arguments, updates page setup and returns nil.
    #
    # @param opts [Hash] Page setup options (e.g. orientation: :landscape, paper_size: 9).
    # @return [Elements::PageSetup, void]
    # @api public
    #: () -> Elements::PageSetup
    #: (**untyped opts) -> void
    def page_setup(**opts)
      return Elements::PageSetup.new(**@page_setup) if opts.empty?

      validated = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::PageSetup, opts), DslHelpers::PAGE_SETUP_ENUMS)
      @page_setup.merge!(validated)
      @sheet_properties[:fit_to_page] = true if (validated.key?(:fit_to_width) || validated.key?(:fit_to_height)) && !@sheet_properties.key?(:fit_to_page)
      nil
    end

    # Sets page setup configuration.
    #
    # @param opts [Hash, Elements::PageSetup]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageSetup opts) -> void
    def page_setup=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @page_setup = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::PageSetup, h), DslHelpers::PAGE_SETUP_ENUMS)
      nil
    end

    # Returns whether page setup fits content to page width/height.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def fit_to_page?
      @sheet_properties[:fit_to_page] ? true : false
    end

    # Sets whether page setup fits content to page width/height.
    #
    # @param enabled [Boolean, nil] Whether to fit to page.
    # @return [Boolean]
    # @api public
    #: (bool? enabled) -> bool?
    def fit_to_page=(enabled)
      val = enabled ? true : false
      @sheet_properties[:fit_to_page] = val
      if val
        @sheet_properties[:page_setup_properties] = (@sheet_properties[:page_setup_properties] || {}).merge(fit_to_page: true)
      elsif @sheet_properties[:page_setup_properties].is_a?(Hash)
        @sheet_properties[:page_setup_properties] = @sheet_properties[:page_setup_properties].merge(fit_to_page: false)
      end
      val
    end

    # Configures or queries headers and footers for printing (<headerFooter>).
    #
    # When called with no arguments, returns the {Elements::HeaderFooter} value object.
    # When called with keyword arguments, updates headers and footers and returns nil.
    #
    # @param opts [Hash] Header and footer options (e.g. odd_header: "&CHeader Text").
    # @return [Elements::HeaderFooter, void]
    # @api public
    #: () -> Elements::HeaderFooter
    #: (**untyped opts) -> void
    def header_footer(**opts)
      return Elements::HeaderFooter.new(**@header_footer) if opts.empty?

      @header_footer.merge!(DslHelpers.validate_strict_keywords(Elements::HeaderFooter, opts))
      nil
    end

    # Sets header and footer configuration.
    #
    # @param opts [Hash, Elements::HeaderFooter]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::HeaderFooter opts) -> void
    def header_footer=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @header_footer = DslHelpers.validate_strict_keywords(Elements::HeaderFooter, h)
      nil
    end

    # Configures or queries print options (<printOptions>).
    #
    # When called with no arguments, returns the {Elements::PrintOptions} value object.
    # When called with keyword options, configures print options and returns nil.
    #
    # @param opts [Hash] Additional print options.
    # @return [Elements::PrintOptions, void]
    # @api public
    #: () -> Elements::PrintOptions
    #: (**untyped opts) -> void
    def print_options(**opts)
      return Elements::PrintOptions.new(**@print_options) if opts.empty?

      @print_options.merge!(DslHelpers.validate_strict_keywords(Elements::PrintOptions, opts))
      nil
    end

    # Replaces print options with the given hash or {Elements::PrintOptions} object.
    #
    # @param opts [Hash, Elements::PrintOptions]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PrintOptions opts) -> void
    def print_options=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @print_options = DslHelpers.validate_strict_keywords(Elements::PrintOptions, h)
      nil
    end

    # Adds a defined name (named range or formula) scoped to this sheet or workbook.
    # Bare cell references and coordinate keywords are automatically formatted with sheet quotes and absolute $ references.
    #
    # @param name [String] Defined name identifier.
    # @param value [Object, nil] Cell reference, formula, or constant.
    # @param hidden [Boolean] Whether the defined name is hidden from Excel's UI.
    # @param columns [Integer, String, nil] Column index or letter for coordinate-based reference.
    # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference.
    # @param range [String, nil] Cell range reference (e.g. "A1:A10").
    # @param sheet [String, nil] Reference sheet name (defaults to current sheet).
    # @param scope [String, Symbol, nil] Scope identifier (:workbook or sheet name).
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?sheet: String?, ?scope: (String | Symbol)?) -> void
    def defined_name(name, value = nil, hidden: false, columns: nil, rows: nil, range: nil, sheet: nil, scope: nil)
      local_sheet = DslHelpers.resolve_defined_name_scope(scope, current_sheet: @name)
      if @strict_excel_mode
        DslHelpers.validate_defined_name!(name)
        DslHelpers.check_duplicate_defined_name!(name, local_sheet, @existing_defined_names)
        DslHelpers.check_duplicate_defined_name!(name, local_sheet, @defined_names)
      end
      ref_sheet = sheet || @name
      normalized_val = DslHelpers.normalize_defined_name_value(value, sheet: ref_sheet, columns: columns, rows: rows, range: range)
      entry = { name: name, value: normalized_val, hidden: hidden }
      entry[:local_sheet_name] = local_sheet if local_sheet
      @defined_names << entry
    end

    # Returns the print area for the worksheet, or nil if none.
    #
    # @example Get print area range
    #   sheet.print_area #=> "A1:H50"
    #
    # @return [String, nil]
    # @api public
    attr_reader :print_area #: String?

    # Sets the print area for the worksheet.
    #
    # @param range [String, nil] Cell range (e.g. "A1:H50").
    # @return [String, nil]
    # @api public
    #: (String? range) -> String?
    def print_area=(range)
      DslHelpers.validate_print_area!(range) unless range.nil?
      @print_area = range&.to_s
    end

    # Sets or gets repeating print titles (rows and/or columns) for pagination.
    #
    # When called with no arguments, returns the {Elements::PrintTitles} value object or nil.
    # When called with arguments, updates print titles and returns nil.
    #
    # @example Set repeating header rows
    #   sheet.print_titles(rows: "1:2")
    #
    # @example Get repeating print titles
    #   sheet.print_titles #=> #<Xlsxrb::Elements::PrintTitles ...>
    #
    # @param rows [String, Integer, Range, nil] Repeating row range (e.g. "1:2" or 0-based 0..1).
    # @param columns [String, Integer, Symbol, Range, nil] Repeating column range (e.g. "A:B" or 0..1).
    # @return [Elements::PrintTitles, nil, void]
    # @api public
    #: () -> Elements::PrintTitles?
    #: (?rows: (String | Integer | Range[Integer])?, ?columns: (String | Integer | Symbol | Range[untyped])?) -> void
    def print_titles(rows: nil, columns: nil)
      return @print_titles ? Elements::PrintTitles.new(**@print_titles) : nil if rows.nil? && columns.nil?

      norm_rows = rows.nil? ? @print_titles&.rows : DslHelpers.normalize_print_titles_rows(rows)
      norm_cols = columns.nil? ? @print_titles&.columns : DslHelpers.normalize_print_titles_columns(columns)
      @print_titles = Elements::PrintTitles.new(rows: norm_rows, columns: norm_cols)
      nil
    end

    # Sets repeating print titles for the worksheet.
    #
    # @param opts [Elements::PrintTitles, Hash, nil] Options with :rows and/or :columns.
    # @return [Elements::PrintTitles, Hash, nil]
    # @api public
    #: (Elements::PrintTitles | Hash[Symbol, untyped] | nil opts) -> (Elements::PrintTitles | Hash[Symbol, untyped] | nil)
    def print_titles=(opts)
      if opts.nil?
        @print_titles = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        print_titles(**h)
      end
      opts
    end

    # Sets or queries sheet-level protection with optional password hashing (<sheetProtection>).
    #
    # When called with no arguments, returns the {Elements::SheetProtection} value object or nil.
    # When called with keyword arguments, sets sheet protection and returns nil.
    #
    # @param opts [Hash] Protection options (e.g. password: "secret", allow_sort: true, allow_select_locked_cells: false).
    # @return [Elements::SheetProtection, nil, void]
    # @api public
    #: () -> Elements::SheetProtection?
    #: (**untyped opts) -> void
    def sheet_protection(**opts)
      if opts.empty?
        @sheet_protection ? Elements::SheetProtection.new(**@sheet_protection) : nil
      else
        @sheet_protection = DslHelpers.normalize_protection_options(opts, element_class: Elements::SheetProtection)
        nil
      end
    end

    # Sets or clears sheet protection configuration.
    #
    # @param opts [Elements::SheetProtection, Hash, Boolean, nil]
    # @return [void]
    # @api public
    #: (Elements::SheetProtection | Hash[Symbol, untyped] | bool | nil opts) -> void
    def sheet_protection=(opts)
      if opts.nil? || opts == false
        @sheet_protection = nil
      elsif opts == true
        @sheet_protection = DslHelpers.normalize_protection_options({ sheet: true }, element_class: Elements::SheetProtection)
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        @sheet_protection = DslHelpers.normalize_protection_options(h, element_class: Elements::SheetProtection)
      end
      nil
    end

    # Inserts an embedded image from raw binary data.
    #
    # @param file_data [String] Binary image data.
    # @param ext [String] File extension ("png", "jpeg", etc.).
    # @param from_column [Integer, nil] Top-left starting column (0-based).
    # @param from_row [Integer] Top-left starting row (0-based).
    # @param to_column [Integer, nil] Bottom-right ending column (0-based).
    # @param to_row [Integer] Bottom-right ending row (0-based).
    # @param opts [Hash] Additional image anchoring options.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO file_data, ?extension: (String | Symbol)?, ?from_column: ::Integer?, ?from_row: ::Integer, ?to_column: ::Integer?, ?to_row: ::Integer, **untyped opts) -> void
    def image(file_data, extension: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 10, **opts)
      bytes = DslHelpers.read_image_bytes(file_data, context: "image")
      final_ext, _mime = DslHelpers.normalize_image_format(bytes, extension: extension, context: "image")
      opts = opts.empty? ? {} : DslHelpers.validate_enum_fields!(DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::IMAGE_KEYS, context: "image", aliases: { ext: :extension }), { edit_as: :edit_as })
      opts[:line_color] = DslHelpers.normalize_drawing_color!(opts[:line_color], context: "image line_color") if opts.key?(:line_color)
      fc = from_column || 0
      tc = to_column || 5
      img = {
        file_data: bytes, extension: final_ext, name: "",
        from_column: fc, from_row: from_row, to_column: tc, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0,
        edit_as: :one_cell
      }
      img.merge!(opts)
      %i[width_emu height_emu].each do |dim|
        next unless img.key?(dim) && !img[dim].nil?

        val = img[dim]
        raise ArgumentError, "Invalid image #{dim}: #{val.inspect} (expected non-negative Integer)" unless val.is_a?(Integer) && val >= 0
      end
      raise ArgumentError, "image width_emu and height_emu must both be provided together" if img[:width_emu].nil? != img[:height_emu].nil?

      DslHelpers.validate_drawing_anchor!(
        from_column: img[:from_column], from_row: img[:from_row],
        to_column: img[:to_column], to_row: img[:to_row],
        from_column_offset: img[:from_column_offset], from_row_offset: img[:from_row_offset],
        to_column_offset: img[:to_column_offset], to_row_offset: img[:to_row_offset],
        context: "image"
      )
      @images << img
      nil
    end

    # Gets the worksheet background image (<picture>).
    #
    # @return [Elements::BackgroundImage, nil]
    # @api public
    #: () -> Elements::BackgroundImage?
    def background_image
      return nil unless @background_image

      @background_image.is_a?(Elements::BackgroundImage) ? @background_image : Elements::BackgroundImage.new(**@background_image)
    end

    # Sets the worksheet background image (<picture>).
    #
    # @param val [String, Pathname, IO, StringIO, Hash, Elements::Image, Elements::BackgroundImage, nil] Image data, or a Hash with +:data+ and
    #   optional +:extension+. A String is always the image itself: to use a file, pass a +Pathname+ or +File.binread(path)+.
    # @return [untyped]
    # @api public
    #: (untyped val) -> untyped
    def background_image=(val)
      if val.nil?
        @background_image = nil
        return
      end

      data = val
      inferred_ext = nil
      # SECURITY NOTE: A String is the image itself and is never read as a path. Reading it
      # as one let text that names a file put that file's bytes into the workbook (ADR 0012).
      case data
      when Hash
        raise ArgumentError, "unknown keyword: :ext for background_image; use :extension" if data.key?(:ext)

        inferred_ext = data[:extension] || (data[:filename] && File.extname(data[:filename]).delete_prefix("."))
        data = data[:file_data] || data[:data]
      when Elements::Image
        inferred_ext = File.extname(data.filename).delete_prefix(".").downcase
        data = data.data
      when Elements::BackgroundImage
        inferred_ext = data.extension
        data = data.data
      end

      bytes = DslHelpers.read_image_bytes(data, context: "background_image")
      final_ext, mime = DslHelpers.normalize_image_format(bytes, extension: inferred_ext, context: "background_image")

      @background_image = Elements::BackgroundImage.new(
        data: bytes,
        extension: final_ext,
        path: "background.#{final_ext}",
        content_type: mime
      )
      val
    end

    # Embeds an image into a print header or footer slot (<legacyDrawingHF>).
    #
    # Excel renders the embedded image wherever `&G` appears in the matching `header_footer`
    # field (for example `header_footer(odd_header: "&L&G")` with `position: :left_header`).
    # As required by ADR 0012, `data` as a String is always raw binary image bytes and is never read as a path.
    #
    # @param data [String, Pathname, IO, StringIO] Raw binary image bytes, Pathname, or readable IO.
    # @param position [Symbol] Target header/footer slot (`:left_header`, `:center_header`,
    #   `:right_header`, `:left_footer`, `:center_footer`, `:right_footer`, `*_even`, `*_first`).
    # @param extension [String, Symbol, nil] Optional expected image format extension; auto-detected from bytes when nil.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO data, ?position: Symbol, ?extension: (String | Symbol)?) -> void
    def header_footer_image(data, position: :left_header, extension: nil)
      @header_footer_images << DslHelpers.normalize_header_footer_image(data, position: position, extension: extension)
      nil
    end

    # Inserts a drawing shape (e.g. rectangle, callout, arrow).
    #
    # @param preset [Symbol] Shape preset name (e.g. :rect, :round_rect).
    # @param text [String, nil] Shape label text.
    # @param from_column [Integer, nil] Top-left column.
    # @param from_row [Integer] Top-left row.
    # @param to_column [Integer, nil] Bottom-right column.
    # @param to_row [Integer] Bottom-right row.
    # @param opts [Hash] Additional shape formatting options.
    # @return [void]
    # @api public
    #: (?preset: Symbol, ?text: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer, **untyped opts) -> void
    def shape(preset: :rect, text: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 5, **opts)
      preset = Elements::Enums.normalize_input!(:shape_preset, preset, name: :preset) ||
               raise(ArgumentError, "Invalid preset: nil (expected a canonical Symbol)")
      opts = opts.empty? ? {} : DslHelpers.normalize_shape_colors!(DslHelpers.validate_enum_fields!(DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SHAPE_KEYS, context: "shape"), { edit_as: :edit_as }))
      fc = from_column || 0
      tc = to_column || 5
      shape_data = {
        preset: preset, text: text,
        from_column: fc, from_row: from_row, to_column: tc, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0
      }
      shape_data[:name] = opts.delete(:name) || "Shape #{@shapes.size + 1}"
      shape_data.merge!(opts)
      DslHelpers.validate_drawing_anchor!(
        from_column: shape_data[:from_column], from_row: shape_data[:from_row],
        to_column: shape_data[:to_column], to_row: shape_data[:to_row],
        from_column_offset: shape_data[:from_column_offset], from_row_offset: shape_data[:from_row_offset],
        to_column_offset: shape_data[:to_column_offset], to_row_offset: shape_data[:to_row_offset],
        context: "shape"
      )
      @shapes << shape_data
      nil
    end

    # Gets the sheet visibility state (:visible, :hidden, or :very_hidden).
    #
    # @return [Symbol]
    # @api public
    attr_reader :state #: Symbol

    # Sets the sheet visibility state (:visible, :hidden, or :very_hidden).
    #
    # @param new_state [Symbol] The new state.
    # @return [Symbol]
    # @api public
    #: (Symbol new_state) -> Symbol
    def state=(new_state)
      @state = Elements::Enums.normalize_input!(:sheet_state, new_state, name: :state) ||
               raise(ArgumentError, "Invalid sheet state: nil (expected :visible, :hidden, or :very_hidden)")
    end

    # Gets the worksheet tab color.
    #
    # @return [Elements::Color, nil]
    # @api public
    #: () -> Elements::Color?
    def tab_color
      @sheet_properties[:tab_color]
    end

    # Sets the tab color of this worksheet.
    #
    # @param spec [Elements::Color, String, Symbol, Hash, nil] Tab color specification.
    # @return [Elements::Color, nil]
    # @api public
    #: (Elements::Color | String | Symbol | Hash[Symbol, untyped] | nil spec) -> Elements::Color?
    def tab_color=(spec)
      @sheet_properties[:tab_color] = DslHelpers.normalize_tab_color(spec)
    end

    # Sets a single sheet property.
    #
    # Configures or queries sheet properties (<sheetPr>).
    #
    # When called with no arguments, returns the {Elements::SheetProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @param opts [Hash] Additional sheet properties.
    # @return [Elements::SheetProperties, void]
    # @api public
    #: () -> Elements::SheetProperties
    #: (**untyped opts) -> void
    def sheet_properties(**opts)
      return Elements::SheetProperties.new(**@sheet_properties) if opts.empty?

      validated = DslHelpers.normalize_sheet_properties_options(opts)
      @sheet_properties.merge!(validated)
      @sheet_properties[:page_setup_properties] = (@sheet_properties[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      nil
    end

    # Replaces worksheet properties with the given hash or {Elements::SheetProperties} object.
    #
    # @param opts [Hash, Elements::SheetProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetProperties opts) -> void
    def sheet_properties=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      validated = DslHelpers.normalize_sheet_properties_options(h)
      validated[:page_setup_properties] = (validated[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      @sheet_properties = validated
      nil
    end

    # Configures or queries sheet view display properties (<sheetView>).
    #
    # When called with no arguments, returns the {Elements::SheetView} value object.
    # When called with keyword options, configures view properties and returns nil.
    #
    # @param opts [Hash] Additional view properties.
    # @return [Elements::SheetView, void]
    # @api public
    #: () -> Elements::SheetView
    #: (**untyped opts) -> void
    def sheet_view(**opts)
      return Elements::SheetView.new(**@sheet_view) if opts.empty?

      @sheet_view.merge!(DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::SheetView, opts), DslHelpers::SHEET_VIEW_ENUMS))
      nil
    end

    # Replaces sheet view properties with the given hash or {Elements::SheetView} object.
    #
    # @param opts [Hash, Elements::SheetView]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetView opts) -> void
    def sheet_view=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @sheet_view = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::SheetView, h), DslHelpers::SHEET_VIEW_ENUMS)
      nil
    end

    # Configures or queries sheet format properties (<sheetFormatPr>).
    #
    # When called with no arguments, returns the {Elements::SheetFormat} value object.
    # When called with keyword options, configures format properties and returns nil.
    #
    # @example Using keyword arguments
    #   sheet.sheet_format(default_row_height: 24, default_column_width: 15)
    #
    # @param opts [Hash] Keyword arguments for sheet format properties.
    # @return [Elements::SheetFormat, void]
    # @api public
    #: () -> Elements::SheetFormat
    #: (**untyped opts) -> void
    def sheet_format(**opts)
      return Elements::SheetFormat.new(**@sheet_format) if opts.empty?

      @sheet_format.merge!(DslHelpers.validate_strict_keywords(Elements::SheetFormat, opts))
      nil
    end

    # Replaces sheet format properties with the given hash or {Elements::SheetFormat} object.
    #
    # @param opts [Hash, Elements::SheetFormat]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetFormat opts) -> void
    def sheet_format=(opts)
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @sheet_format = DslHelpers.validate_strict_keywords(Elements::SheetFormat, h)
      nil
    end

    # Inserts a horizontal page break after the specified 0-based row.
    #
    # @param row_index [Integer] 0-based row index.
    # @return [void]
    # @api public
    #: (Integer row_index) -> void
    def row_break(row_index)
      @row_breaks << { id: row_index, max: 16_383, manual: true }
      nil
    end

    # Inserts a vertical page break after the specified column.
    #
    # @param col [Integer, String, Symbol] Column index (0-based) or letter ("B", :B).
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col) -> void
    def column_break(col)
      col_index = Elements::Cell._column_index(col)
      @col_breaks << { id: col_index, max: 1_048_575, manual: true }
      nil
    end

    # Adds a protected range to the worksheet.
    #
    # @param name [String] Name of the protected range.
    # @param sqref [String] Cell range (e.g. "A1:B10").
    # @param password [String, nil] Optional password or hash.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (String name, String sqref, ?password: String?, **untyped opts) -> void
    def protected_range(name, sqref, password: nil, **opts)
      entry = { name: name.to_s, sqref: DslHelpers.validate_sqref!(sqref, context: "protected_range") }
      entry[:password] = password if password
      entry.merge!(opts) unless opts.empty?
      @protected_ranges << DslHelpers.normalize_protection_options(entry, element_class: Elements::ProtectedRange)
      nil
    end

    # Adds a cell watch to the worksheet.
    #
    # @param ref [String] Cell reference (e.g. "A1").
    # @return [void]
    # @api public
    #: (String ref) -> void
    def cell_watch(ref)
      @cell_watches << DslHelpers.validate_cell_ref!(ref, context: "cell_watch")
      nil
    end

    # Adds an ignored error entry for the worksheet.
    #
    # @param sqref [String] Cell range reference (e.g. "A1" or "A1:B10").
    # @param opts [Hash] Error check flags to ignore (e.g. number_stored_as_text: true, eval_error: true).
    # @return [void]
    # @api public
    #: (String sqref, ?eval_error: bool, ?two_digit_text_year: bool, ?number_stored_as_text: bool, ?formula: bool, ?formula_range: bool, ?unlocked_formula: bool, ?empty_cell_reference: bool, ?list_data_validation: bool, ?calculated_column: bool) -> void
    def ignored_error(sqref, **opts)
      @ignored_errors << DslHelpers.validate_strict_keywords(Elements::IgnoredError, opts.merge(sqref: DslHelpers.validate_sqref!(sqref, context: "ignored_error")))
      nil
    end

    # Returns ignored error rules configured for this worksheet.
    #
    # @return [Array<Elements::IgnoredError>]
    # @api public
    #: () -> Array[Elements::IgnoredError]
    def ignored_errors
      @ignored_errors.map { |ie| ie.is_a?(Elements::IgnoredError) ? ie : Elements::IgnoredError.new(**ie) }.freeze
    end

    # Gets phonetic (furigana) guide properties for the sheet.
    #
    # @return [Elements::PhoneticProperties, nil]
    # @api public
    #: () -> Elements::PhoneticProperties?
    def phonetic_properties
      return nil unless @phonetic_properties

      @phonetic_properties.is_a?(Elements::PhoneticProperties) ? @phonetic_properties : Elements::PhoneticProperties.new(**@phonetic_properties)
    end

    # Sets phonetic (furigana) guide properties for the sheet.
    #
    # @param spec [Hash, Integer, nil] Options hash or font ID integer.
    # @return [Hash[Symbol, untyped], Integer, nil]
    # @api public
    #: (Hash[Symbol, untyped] | Integer | nil spec) -> (Hash[Symbol, untyped] | Integer | nil)
    def phonetic_properties=(spec)
      if spec.nil?
        @phonetic_properties = nil
      else
        props = if spec.is_a?(Hash)
                  spec.dup
                elsif spec.is_a?(Integer)
                  { font_id: spec }
                else
                  {}
                end
        @phonetic_properties = WorksheetBuilder.normalize_phonetic_properties(props)
      end
      spec
    end

    # Normalizes phonetic properties to OOXML schema values.
    #
    # @param props [Hash, nil]
    # @return [Hash[Symbol, untyped], nil]
    # @api private
    #: (Hash[untyped, untyped]? props) -> Hash[Symbol, untyped]?
    def self.normalize_phonetic_properties(props)
      return nil if props.nil? || props.empty?

      raw_font = props[:font_id] || props["font_id"] || props[:fontId] || props["fontId"] || 0
      raw_type = props.key?(:type) ? props[:type] : props["type"]
      type_sym = Elements::Enums.normalize_input!(:phonetic_type, raw_type, name: :type)

      raw_align = props.key?(:alignment) ? props[:alignment] : props["alignment"]
      align_sym = Elements::Enums.normalize_input!(:phonetic_alignment, raw_align, name: :alignment)

      res = { font_id: raw_font.to_i }
      res[:type] = type_sym if type_sym
      res[:alignment] = align_sym if align_sym
      res
    end

    # Gets the internal code name of the worksheet.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      @sheet_properties[:code_name]
    end

    # Sets the internal code name of the worksheet.
    #
    # @param val [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil val) -> String?
    def code_name=(val)
      @sheet_properties[:code_name] = val&.to_s
    end

    # Configures or queries worksheet calculation properties (<sheetCalcPr>).
    #
    # When called with no arguments, returns the {Elements::SheetCalcProperties} value object or nil.
    # When called with keyword options, updates calculation properties and returns nil.
    #
    # @param opts [Hash] Calculation properties options (e.g. `full_calc_on_load: true`).
    # @return [Elements::SheetCalcProperties, nil, void]
    # @api public
    #: () -> Elements::SheetCalcProperties?
    #: (**untyped opts) -> void
    def sheet_calc_properties(**opts)
      return @sheet_calc_pr && Elements::SheetCalcProperties.new(**@sheet_calc_pr) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::SheetCalcProperties, opts)
      @sheet_calc_pr = (@sheet_calc_pr || {}).merge(validated)
      nil
    end

    # Sets worksheet calculation properties (<sheetCalcPr>).
    #
    # @param spec [Hash, Elements::SheetCalcProperties, nil] Calculation properties hash or value object.
    # @return [Hash, Elements::SheetCalcProperties, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::SheetCalcProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalcProperties | nil)
    def sheet_calc_properties=(spec)
      @sheet_calc_pr = if spec.nil?
                         nil
                       else
                         DslHelpers.validate_strict_keywords(Elements::SheetCalcProperties, spec.to_h)
                       end
      spec
    end

    # Builds and returns the in-memory {Elements::Worksheet}. Cells carry their style
    # names; {WorkbookBuilder#build} resolves them to style indexes.
    #
    # @deprecated Read the sheet from the workbook that {Xlsxrb.build} returns. This
    #   method will be private in version 0.3.0.
    # @return [Elements::Worksheet]
    # @api public
    #: () -> Elements::Worksheet
    def build
      Deprecation.warn("WorksheetBuilder#build is deprecated; read the sheet from the workbook that Xlsxrb.build returns. It will be private in version 0.3.0.")
      snapshot(@rows.dup.freeze).worksheet
    end

    # Ends the sheet block: rows can no longer be added, and the sheet's state is taken
    # as it is now.
    #
    # @return [Snapshot]
    # @api private
    #: () -> Snapshot
    def close
      @closed = true
      snapshot(@rows.freeze)
    end

    # Internal: returns styles for later processing by WorkbookBuilder
    # @return [Hash{String => StyleBuilder}]
    # @api private
    attr_reader :styles #: Hash[String, StyleBuilder]

    private

    #: () -> void
    def check_open!
      raise Error, "Sheet '#{@name}' is closed: add its rows inside its sheet block" if @closed
    end

    # The style that a Date or Time cell without a cell style inherits, to give the cell
    # in its place: the row style, or the sheet's column style in a row without one. The
    # workbook then gives the cell a variant of that style with the default date or
    # date-time format, so it keeps the style's font, fill, and border, as StreamWriter
    # does. Returns nil for a style index or for no style.
    #: (untyped row_style, Integer column_index) -> (String | Symbol | Hash[Symbol, untyped])?
    def inherited_date_style(row_style, column_index)
      style = if !row_style.nil?
                row_style
              elsif @column_style_clocks.key?(column_index)
                @columns.find { |column| column.index == column_index }&.style_index
              end
      style if style.is_a?(String) || style.is_a?(Symbol) || style.is_a?(Hash)
    end

    # Returns the number format code of the sheet style named +style_name+, if it has one.
    #: (untyped style_name) -> String?
    def format_code_of(style_name)
      number_format = @styles[style_name]&.number_format
      return nil unless number_format

      number_format.is_a?(String) ? number_format : Ooxml::Utils::BUILTIN_NUM_FMT_CODES[number_format]
    end

    #: (Array[PendingRow] rows) -> Snapshot
    def snapshot(rows)
      hl_hash = {}
      @hyperlinks.each do |h|
        if h.is_a?(Elements::Hyperlink)
          ref_val = h.ref if h.respond_to?(:ref)
          ref_val ||= h.cell if h.respond_to?(:cell)
          ref = ref_val.to_s.upcase
          hl_hash[ref] = h unless ref.empty?
        else
          ref = (h[:cell] || h[:ref]).to_s.upcase
          entry = {}
          entry[:url] = h[:url] if h[:url]
          entry[:display] = h[:display] if h[:display]
          entry[:tooltip] = h[:tooltip] if h[:tooltip]
          entry[:location] = h[:location] if h[:location]
          hl_hash[ref] = Elements::Hyperlink.new(**entry) unless entry.empty?
        end
      end

      cm_hash = {}
      @comments.each do |c|
        obj = c.is_a?(Elements::Comment) ? c : Elements::Comment.new(**c)
        ref = (obj.respond_to?(:ref) ? obj.ref : obj[:ref]).to_s.upcase
        cm_hash[ref] = obj
      end

      tc_hash = {}
      @threaded_comments.each do |c|
        obj = c.is_a?(Elements::ThreadedComment) ? c : Elements::ThreadedComment.new(**c)
        ref = (obj.respond_to?(:ref) ? obj.ref : obj[:ref]).to_s.upcase
        (tc_hash[ref] ||= []) << obj
      end

      img_objects = @images.map.with_index do |img, idx|
        if img.is_a?(Elements::Image)
          img
        else
          ext = (img[:extension] || img[:ext] || "png").to_s.downcase
          img_opts = img.except(:file_data, :extension, :ext)
          Elements::Image.new(
            filename: "image#{idx + 1}.#{ext}",
            content_type: Elements::Image::MIME_TYPES.fetch(ext, "application/octet-stream"),
            data: img[:file_data]&.b,
            **img_opts
          )
        end
      end

      shape_id_base = img_objects.size + @charts.size + 2
      shape_objects = @shapes.map.with_index do |s, si|
        if s.is_a?(Elements::Shape)
          s.id.nil? ? s.with(id: shape_id_base + si) : s
        elsif s[:id].nil?
          s.merge(id: shape_id_base + si)
        else
          s
        end
      end

      frame = Elements::Worksheet.new(
        name: @name, rows: [], columns: @columns, charts: @charts,
        conditional_formats: @conditional_formats,
        data_validations: @data_validations,
        unmapped_data: {},
        state: @state,
        hyperlinks: hl_hash,
        comments: @comments,
        threaded_comments: @threaded_comments,
        images: img_objects,
        print_area: @print_area,
        print_titles: @print_titles,
        sparkline_groups: @sparkline_groups,
        merged_cells: @merge_cells_ranges,
        auto_filter: @auto_filter,
        tables: @tables,
        shapes: shape_objects,
        freeze_pane: @freeze_pane,
        split_pane: @split_pane,
        filter_columns: @filter_columns,
        sort_state: @sort_state,
        page_setup: @page_setup,
        page_margins: @page_margins,
        header_footer: @header_footer,
        print_options: @print_options,
        sheet_protection: @sheet_protection,
        sheet_view: @sheet_view,
        sheet_properties: @sheet_properties,
        sheet_format: @sheet_format,
        row_breaks: @row_breaks,
        column_breaks: @col_breaks,
        protected_ranges: @protected_ranges,
        cell_watches: @cell_watches,
        ignored_errors: @ignored_errors,
        phonetic_properties: @phonetic_properties,
        selection: @selection,
        sheet_calc_properties: @sheet_calc_pr,
        background_image: @background_image,
        header_footer_images: @header_footer_images,
        pivot_tables: @pivot_tables
      )
      Snapshot.new(frame, rows, hl_hash, cm_hash, tc_hash, @column_style_clocks.dup)
    end
  end

  class WorksheetBuilder
    # A row as given to {WorksheetBuilder#row}, kept until the workbook resolves its
    # style names, so that its cells are created once.
    #
    # @api private
    class PendingRow # :nodoc: all
      attr_reader :index #: Integer
      # Cell values; Hashes with :formula and rich text runs are already converted.
      attr_reader :values #: Array[untyped]
      # Style of each cell: a name, an index, or nil; or one of these for every cell.
      attr_reader :styles #: untyped
      # Number format codes of the cells' sheet styles: an Array, one code, or nil.
      attr_reader :format_codes #: untyped
      # Number of columns the row spans, including styled cells past the last value.
      attr_reader :width #: Integer
      attr_reader :height #: (Float | Integer)?
      attr_reader :hidden #: untyped
      attr_reader :custom_height #: bool
      attr_reader :collapsed #: untyped
      attr_reader :outline_level #: Integer?
      # The row style as given: a name, an index, an inline Hash, or nil.
      attr_reader :style #: untyped
      # The style log clock when the row was added: its styles are the definitions made before.
      attr_reader :clock #: Integer

      #: (Integer index, Array[untyped] values, untyped styles, untyped format_codes, Integer width, (Float | Integer)? height, untyped hidden, bool custom_height, untyped collapsed, Integer? outline_level, untyped style, Integer clock) -> void
      def initialize(index, values, styles, format_codes, width, height, hidden, custom_height, collapsed, outline_level, style, clock)
        @index = index
        @values = values
        @styles = styles
        @format_codes = format_codes
        @width = width
        @height = height
        @hidden = hidden
        @custom_height = custom_height
        @collapsed = collapsed
        @outline_level = outline_level
        @style = style
        @clock = clock
      end

      #: (hidden: untyped, collapsed: untyped, outline_level: Integer?) -> PendingRow
      def with_outline(hidden:, collapsed:, outline_level:)
        PendingRow.new(@index, @values, @styles, @format_codes, @width, @height, hidden, @custom_height, collapsed, outline_level, @style, @clock)
      end

      # Returns whether every cell of the row is within Excel's row and column limits.
      #: () -> bool
      def within_limits?
        Elements::Cell.valid_coordinates?(@index, 0) && @width <= 16_384
      end

      # Returns the row's cells with their style names, as {WorksheetBuilder#build} gives them.
      #: () -> Array[Elements::Cell]
      def named_cells
        values = @values
        styles = @styles
        codes = @format_codes
        style_lookup = styles.is_a?(Array)
        code_lookup = codes.is_a?(Array)
        all_valid = within_limits?
        cells = [] #: Array[Elements::Cell]
        col_index = 0
        while col_index < @width
          value = col_index < values.size ? values[col_index] : nil
          style = style_lookup ? styles[col_index] : styles
          unless value.nil? && style.nil?
            code = code_lookup ? codes[col_index] : codes
            cells << PendingRow.cell(@index, col_index, value, style, code, all_valid || Elements::Cell.valid_coordinates?(@index, col_index))
          end
          col_index += 1
        end
        cells
      end

      #: (Array[Elements::Cell] cells, untyped style_index) -> Elements::Row
      def to_row(cells, style_index)
        Elements::Row.new(
          index: @index,
          cells: cells,
          height: @height,
          hidden: @hidden,
          custom_height: @custom_height,
          collapsed: @collapsed,
          outline_level: @outline_level,
          style_index: style_index,
          unmapped_data: Elements::EMPTY_HASH
        )
      end

      # Creates a cell for +value+ with +style+ (a name, an index, or nil).
      # +valid_coordinates+ tells whether the cell is within Excel's limits; a valid cell
      # has no errors, so it skips the checks of Cell.new.
      #: (Integer row_index, Integer column_index, untyped value, untyped style, String? format_code, bool valid_coordinates) -> Elements::Cell
      def self.cell(row_index, column_index, value, style, format_code, valid_coordinates)
        formula = nil
        if value.is_a?(Elements::Formula)
          formula = value
          value = formula.cached_value
          valid_coordinates &&= Elements::Cell.valid_value?(value)
        end
        raw_value = Elements::Cell._raw_value_for(value)
        if valid_coordinates && !style.is_a?(Integer)
          Elements::Cell.fast_create(row_index, column_index, value, style, formula, raw_value, format_code)
        else
          Elements::Cell.new(row_index: row_index, column_index: column_index, value: value, formula: formula,
                             style: style, raw_value: raw_value, number_format: format_code)
        end
      end
    end

    # The state of a sheet when its block ended: the worksheet without its rows, the
    # pending rows, and the hyperlinks and comments to attach to their cells.
    #
    # @api private
    class Snapshot # :nodoc: all
      # The worksheet with every part except its rows.
      attr_reader :frame #: Elements::Worksheet
      attr_reader :rows #: Array[PendingRow]
      # The style log clock when each column's style was set.
      attr_reader :column_style_clocks #: Hash[Integer, Integer]

      #: (Elements::Worksheet frame, Array[PendingRow] rows, Hash[String, untyped] hyperlinks, Hash[String, untyped] comments, Hash[String, Array[untyped]] threaded_comments, Hash[Integer, Integer] column_style_clocks) -> void
      def initialize(frame, rows, hyperlinks, comments, threaded_comments, column_style_clocks)
        @frame = frame
        @rows = rows
        @column_style_clocks = column_style_clocks
        @hyperlinks = hyperlinks
        @comments = comments
        @threaded_comments = threaded_comments
        @links = !(hyperlinks.empty? && comments.empty? && threaded_comments.empty?)
      end

      # Returns the worksheet with +rows+, or with the rows' named cells by default.
      #: (?Array[Elements::Row]? rows, ?Array[Elements::Column]? columns, ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?date1904: bool, ?images: Array[Elements::Image]?) -> Elements::Worksheet
      def worksheet(rows = nil, columns = nil, styles: nil, date1904: false, images: nil)
        rows ||= @rows.map { |row| row.to_row(attach_links(row.named_cells), row.style) }
        changes = { rows: rows, columns: columns || @frame.columns, errors: nil, date1904: date1904 }
        changes[:styles] = styles if styles
        changes[:images] = images if images
        @frame.with(**changes)
      end

      # Attaches the sheet's hyperlinks and comments to the cells they refer to.
      #: (Array[Elements::Cell] cells) -> Array[Elements::Cell]
      def attach_links(cells)
        return cells unless @links

        cells.map do |cell|
          hl = @hyperlinks[cell.ref]
          cm = @comments[cell.ref]
          tcs = @threaded_comments[cell.ref]
          if hl || cm || tcs
            cell.with(
              hyperlink: hl || cell.hyperlink,
              comment: cm || cell.comment,
              threaded_comments: (tcs ? (cell.threaded_comments + tcs) : cell.threaded_comments)
            )
          else
            cell
          end
        end
      end
    end
  end

  # Stands in for the {Elements::Worksheet} of a sheet defined in {Xlsxrb.build}, as
  # returned by {WorkbookBuilder#sheet}. It answers the same methods with the same
  # results. The worksheet is built the first time one of them is called, or when the
  # object is frozen (as Ractor.make_shareable does), so a sheet whose return value is
  # never used costs nothing.
  #
  # @deprecated Read the sheet from the workbook that {Xlsxrb.build} returns. In version
  #   0.3.0, {WorkbookBuilder#sheet} will return the sheet's {WorksheetBuilder}, and
  #   {WorkbookBuilder#[]} will return the {WorksheetBuilder} of an existing sheet.
  # @api public
  class DeferredWorksheet
    DEPRECATION_MESSAGE = "Using the sheet that WorkbookBuilder#sheet and #[] return is deprecated; " \
                          "read it from the workbook that Xlsxrb.build returns. In version 0.3.0, sheet will return " \
                          "the sheet's WorksheetBuilder, and #[] will return the WorksheetBuilder of an existing sheet." # :nodoc:

    #: (WorksheetBuilder::Snapshot snapshot) -> void
    def initialize(snapshot) # :nodoc:
      @snapshot = snapshot
      @built_worksheet = nil
    end

    # Returns the worksheet, building it on first use.
    #
    # @return [Elements::Worksheet]
    # @api public
    #: () -> Elements::Worksheet
    def worksheet = built_worksheet

    # :stopdoc:
    #: (untyped other) -> bool
    def ==(other)
      built_worksheet == (other.is_a?(DeferredWorksheet) ? other.built_worksheet : other)
    end

    #: (untyped other) -> bool
    def eql?(other)
      built_worksheet.eql?(other.is_a?(DeferredWorksheet) ? other.built_worksheet : other)
    end

    #: () -> Integer
    def hash = built_worksheet.hash

    #: () -> String
    def inspect = built_worksheet.inspect

    #: () -> String
    def to_s = built_worksheet.to_s

    #: (untyped printer) -> untyped
    def pretty_print(printer) = printer.pp(built_worksheet)

    # Builds the worksheet before freezing, so that a frozen stand-in still answers.
    #: () -> self
    def freeze
      built_worksheet
      @snapshot = nil
      super
    end

    # Elements::Worksheet methods, written out as the method_missing policy in
    # ARCHITECTURE.md requires. A test checks that they cover every public method.

    #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Cell?
    def [](ref_or_row, col = nil) = built_worksheet[ref_or_row, col]

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def all?(...) = built_worksheet.all?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def any?(...) = built_worksheet.any?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def auto_filter(...) = built_worksheet.auto_filter(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def background_image(...) = built_worksheet.background_image(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def cell_watches(...) = built_worksheet.cell_watches(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def cells(...) = built_worksheet.cells(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def chain(...) = built_worksheet.chain(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def charts(...) = built_worksheet.charts(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def chunk(...) = built_worksheet.chunk(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def chunk_while(...) = built_worksheet.chunk_while(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def code_name(...) = built_worksheet.code_name(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def collect(...) = built_worksheet.collect(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def collect_concat(...) = built_worksheet.collect_concat(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def column_breaks(...) = built_worksheet.column_breaks(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def column_range(...) = built_worksheet.column_range(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def columns(...) = built_worksheet.columns(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def comment(...) = built_worksheet.comment(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def comments(...) = built_worksheet.comments(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def comments_by_ref(...) = built_worksheet.comments_by_ref(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def compact(...) = built_worksheet.compact(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def conditional_formats(...) = built_worksheet.conditional_formats(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def count(...) = built_worksheet.count(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def cycle(...) = built_worksheet.cycle(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def data_validations(...) = built_worksheet.data_validations(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def date1904?(...) = built_worksheet.date1904?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def deconstruct(...) = built_worksheet.deconstruct(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def deconstruct_keys(...) = built_worksheet.deconstruct_keys(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def detect(...) = built_worksheet.detect(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def dimension(...) = built_worksheet.dimension(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def dimension_bounds(...) = built_worksheet.dimension_bounds(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def drop(...) = built_worksheet.drop(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def drop_while(...) = built_worksheet.drop_while(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each(...) = built_worksheet.each(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_cell(...) = built_worksheet.each_cell(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_cons(...) = built_worksheet.each_cons(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_entry(...) = built_worksheet.each_entry(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_row(...) = built_worksheet.each_row(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_row_values(...) = built_worksheet.each_row_values(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_slice(...) = built_worksheet.each_slice(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_with_index(...) = built_worksheet.each_with_index(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def each_with_object(...) = built_worksheet.each_with_object(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def entries(...) = built_worksheet.entries(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def errors(...) = built_worksheet.errors(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def filter(...) = built_worksheet.filter(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def filter_columns(...) = built_worksheet.filter_columns(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def filter_map(...) = built_worksheet.filter_map(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def find(...) = built_worksheet.find(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def find_all(...) = built_worksheet.find_all(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def find_index(...) = built_worksheet.find_index(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def first(...) = built_worksheet.first(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def first_row(...) = built_worksheet.first_row(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def fit_to_page?(...) = built_worksheet.fit_to_page?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def flat_map(...) = built_worksheet.flat_map(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def formatted_value(...) = built_worksheet.formatted_value(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def freeze_pane(...) = built_worksheet.freeze_pane(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def full_calc_on_load?(...) = built_worksheet.full_calc_on_load?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def grep(...) = built_worksheet.grep(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def grep_v(...) = built_worksheet.grep_v(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def group_by(...) = built_worksheet.group_by(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def header_footer(...) = built_worksheet.header_footer(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def header_footer_images(...) = built_worksheet.header_footer_images(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def hidden?(...) = built_worksheet.hidden?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def hyperlink(...) = built_worksheet.hyperlink(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def hyperlinks(...) = built_worksheet.hyperlinks(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def ignored_errors(...) = built_worksheet.ignored_errors(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def images(...) = built_worksheet.images(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def images_at(...) = built_worksheet.images_at(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def include?(...) = built_worksheet.include?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def inject(...) = built_worksheet.inject(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def last_row(...) = built_worksheet.last_row(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def lazy(...) = built_worksheet.lazy(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def map(...) = built_worksheet.map(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def max(...) = built_worksheet.max(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def max_by(...) = built_worksheet.max_by(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def member?(...) = built_worksheet.member?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def merged_cells(...) = built_worksheet.merged_cells(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def min(...) = built_worksheet.min(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def min_by(...) = built_worksheet.min_by(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def minmax(...) = built_worksheet.minmax(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def minmax_by(...) = built_worksheet.minmax_by(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def name(...) = built_worksheet.name(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def none?(...) = built_worksheet.none?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def one?(...) = built_worksheet.one?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def outline_properties(...) = built_worksheet.outline_properties(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def pad_empty_cells?(...) = built_worksheet.pad_empty_cells?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def pad_empty_rows?(...) = built_worksheet.pad_empty_rows?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def page_margins(...) = built_worksheet.page_margins(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def page_setup(...) = built_worksheet.page_setup(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def partition(...) = built_worksheet.partition(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def phonetic_properties(...) = built_worksheet.phonetic_properties(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def pivot_tables(...) = built_worksheet.pivot_tables(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def print_area(...) = built_worksheet.print_area(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def print_options(...) = built_worksheet.print_options(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def print_titles(...) = built_worksheet.print_titles(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def protected_ranges(...) = built_worksheet.protected_ranges(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def reduce(...) = built_worksheet.reduce(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def reject(...) = built_worksheet.reject(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def reverse_each(...) = built_worksheet.reverse_each(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def row_at(...) = built_worksheet.row_at(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def row_breaks(...) = built_worksheet.row_breaks(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def row_range(...) = built_worksheet.row_range(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def rows(...) = built_worksheet.rows(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def select(...) = built_worksheet.select(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def selection(...) = built_worksheet.selection(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def shapes(...) = built_worksheet.shapes(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sheet_calc_properties(...) = built_worksheet.sheet_calc_properties(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sheet_format(...) = built_worksheet.sheet_format(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sheet_properties(...) = built_worksheet.sheet_properties(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sheet_protection(...) = built_worksheet.sheet_protection(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sheet_view(...) = built_worksheet.sheet_view(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def slice_after(...) = built_worksheet.slice_after(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def slice_before(...) = built_worksheet.slice_before(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def slice_when(...) = built_worksheet.slice_when(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sort(...) = built_worksheet.sort(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sort_by(...) = built_worksheet.sort_by(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sort_state(...) = built_worksheet.sort_state(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sparkline_groups(...) = built_worksheet.sparkline_groups(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def split_pane(...) = built_worksheet.split_pane(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def state(...) = built_worksheet.state(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def styles(...) = built_worksheet.styles(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def sum(...) = built_worksheet.sum(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def tab_color(...) = built_worksheet.tab_color(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def tables(...) = built_worksheet.tables(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def take(...) = built_worksheet.take(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def take_while(...) = built_worksheet.take_while(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def tally(...) = built_worksheet.tally(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def threaded_comment(...) = built_worksheet.threaded_comment(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def threaded_comments(...) = built_worksheet.threaded_comments(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def threaded_comments_at(...) = built_worksheet.threaded_comments_at(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def threaded_comments_by_ref(...) = built_worksheet.threaded_comments_by_ref(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def to_a(...) = built_worksheet.to_a(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def to_h(...) = built_worksheet.to_h(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def to_set(...) = built_worksheet.to_set(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def trim_empty_rows?(...) = built_worksheet.trim_empty_rows?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def uniq(...) = built_worksheet.uniq(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def unmapped_data(...) = built_worksheet.unmapped_data(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def valid?(...) = built_worksheet.valid?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def very_hidden?(...) = built_worksheet.very_hidden?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def visible?(...) = built_worksheet.visible?(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def with(...) = built_worksheet.with(...)

    #: (*untyped, **untyped) ?{ (*untyped) -> untyped } -> untyped
    def zip(...) = built_worksheet.zip(...)
    # :startdoc:

    protected

    # Returns the worksheet, building it on first use with a deprecation warning that
    # points at the caller of the public method.
    # @api private
    #: () -> Elements::Worksheet
    def built_worksheet
      @built_worksheet ||= begin
        Deprecation.warn(DEPRECATION_MESSAGE, uplevel: 2)
        @snapshot&.worksheet || raise(Error, "worksheet is not available")
      end
    end
  end

  # Builder context for configuring an Excel Table (ListObject) in block form.
  #
  # @api public
  class TableBuilder
    # Initializes a new table builder.
    #
    # @param ref [String, nil] Table range (e.g. "A1:D10").
    # @param columns [Array<String, Symbol, Hash{Symbol => Object}, Elements::TableColumn>, nil] Column header names or definition hashes.
    # @param name [String, nil] Table name identifier.
    # @param display_name [String, nil] Table display name.
    # @param style [String, nil] Built-in table style name (e.g. "TableStyleMedium2").
    # @param opts [Hash] Additional table properties.
    # @api public
    #: (?String? ref, ?columns: Array[untyped]?, ?name: String?, ?display_name: String?, ?style: String?, **untyped opts) -> void
    def initialize(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts)
      @options = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::TABLE_KEYS, context: "TableBuilder")
      if @options.key?(:totals_row)
        Deprecation.warn("Table option totals_row: is deprecated and will be removed in 0.3.0; use totals_row_count: instead.", uplevel: nil)
        tr = @options.delete(:totals_row)
        unless @options.key?(:totals_row_count)
          @options[:totals_row_count] = if tr == true
                                          1
                                        elsif tr == false
                                          0
                                        else
                                          tr.to_i
                                        end
        end
      end
      @options[:ref] = ref if ref
      if columns
        col_list = columns.is_a?(Array) ? columns.dup : [columns]
        col_list.each { |c| DslHelpers.validate_enum_fields!(c, { totals_row_function: :totals_row_function }) if c.is_a?(Hash) }
        @options[:columns] = col_list
      end
      @options[:name] = name if name
      @options[:display_name] = display_name if display_name
      @options[:style] = style if style
    end

    # Returns the cell range reference for the table.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def ref
      @options[:ref]
    end

    # Sets the cell range reference for the table.
    #
    # @param val [String] Cell range reference (e.g. "A1:D10").
    # @return [String]
    # @api public
    #: (String val) -> String
    def ref=(val)
      @options[:ref] = val.to_s
    end

    # Returns column definitions for the table.
    #
    # @return [Array<Elements::TableColumn>]
    # @api public
    #: () -> Array[Elements::TableColumn]
    def columns
      (@options[:columns] || []).each_with_index.map do |c, idx|
        if c.is_a?(Elements::TableColumn)
          c
        elsif c.is_a?(Hash)
          Elements::TableColumn.new(id: idx + 1, **c)
        else
          Elements::TableColumn.new(id: idx + 1, name: c.to_s)
        end
      end
    end

    # Sets the column definitions for the table.
    #
    # @param cols [Array<String, Symbol, Hash, Elements::TableColumn>, String, Symbol, Hash, Elements::TableColumn]
    # @return [Array<Object>]
    # @api public
    #: (Array[untyped] | String | Symbol | Hash[Symbol, untyped] | Elements::TableColumn cols) -> Array[untyped]
    def columns=(cols)
      @options[:columns] = cols.is_a?(Array) ? cols : [cols]
    end

    # Appends a single column name or column definition.
    #
    # @param col [String, Hash, Symbol] Column header name or definition.
    # @param opts [Hash] Column options (e.g. totals_row_function, totals_row_label, formula, totals_row_formula).
    # @return [void]
    # @api public
    #: (String | Symbol | Hash[Symbol, untyped] col, **untyped opts) -> void
    def column(col, **opts)
      validated_opts = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::TABLE_COLUMN_KEYS, context: "TableBuilder#column")
      col_spec = if col.is_a?(Hash)
                   validated_col = DslHelpers.validate_allowed_keywords(col, allowed: DslHelpers::TABLE_COLUMN_KEYS, context: "TableBuilder#column")
                   validated_opts.empty? ? validated_col : validated_col.merge(validated_opts)
                 elsif validated_opts.empty?
                   col
                 else
                   validated_opts.merge(name: col.to_s)
                 end
      DslHelpers.validate_enum_fields!(col_spec, { totals_row_function: :totals_row_function }) if col_spec.is_a?(Hash)
      (@options[:columns] ||= []) << col_spec
      nil
    end

    # Appends a calculated column with formula and options.
    #
    # @param name [String, Symbol] The column name.
    # @param formula [String] The formula for the calculated column (e.g. "[@Qty]*[@Price]").
    # @param opts [Hash] Additional column options.
    # @return [void]
    # @api public
    #: (String | Symbol name, String formula, **untyped opts) -> void
    def calculated_column(name, formula, **opts)
      column(name, formula: formula, **opts)
    end

    # Returns the internal name identifier of the table.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def name
      @options[:name]
    end

    # Sets the internal name identifier of the table.
    #
    # @param val [String] Table name identifier.
    # @return [String]
    # @api public
    #: (String val) -> String
    def name=(val)
      @options[:name] = val.to_s
    end

    # Returns the table display name used in structured formulas.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def display_name
      @options[:display_name]
    end

    # Sets the table display name used in structured formulas.
    #
    # @param val [String] Table display name.
    # @return [String]
    # @api public
    #: (String val) -> String
    def display_name=(val)
      @options[:display_name] = val.to_s
    end

    # Returns the built-in Excel table style name (e.g. "TableStyleMedium2").
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def style
      @options[:style]
    end

    # Sets the built-in Excel table style name.
    #
    # @param val [String] Built-in table style name.
    # @return [String]
    # @api public
    #: (String val) -> String
    def style=(val)
      @options[:style] = val.to_s
    end

    # Returns whether alternating row stripes are shown.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_row_stripes?
      @options[:show_row_stripes] ? true : false
    end

    # Sets whether alternating row stripes are shown.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_row_stripes=(val)
      @options[:show_row_stripes] = val ? true : false
    end

    # Returns whether alternating column stripes are shown.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_column_stripes?
      @options[:show_column_stripes] ? true : false
    end

    # Sets whether alternating column stripes are shown.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_column_stripes=(val)
      @options[:show_column_stripes] = val ? true : false
    end

    # Returns whether special formatting is applied to the first column.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_first_column?
      @options[:show_first_column] ? true : false
    end

    # Sets whether special formatting is applied to the first column.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_first_column=(val)
      @options[:show_first_column] = val ? true : false
    end

    # Returns whether special formatting is applied to the last column.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_last_column?
      @options[:show_last_column] ? true : false
    end

    # Sets whether special formatting is applied to the last column.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_last_column=(val)
      @options[:show_last_column] = val ? true : false
    end

    # Returns the number of totals rows in the table.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def totals_row_count
      @options[:totals_row_count]
    end

    # Sets the number of totals rows in the table.
    #
    # @param val [Integer] Number of totals rows.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def totals_row_count=(val)
      @options[:totals_row_count] = val.to_i
    end

    # Returns whether the table has a totals row.
    #
    # @deprecated Use {#totals_row_count} or {#totals_row_shown?} instead. Removed in 0.3.0.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def totals_row?
      Deprecation.warn("TableBuilder#totals_row? is deprecated and will be removed in 0.3.0; use totals_row_count or totals_row_shown? instead.", uplevel: 1)
      rc = @options[:totals_row_count]
      if rc
        rc.positive?
      else
        @options[:totals_row] ? true : false
      end
    end

    # Enables or disables the table totals row (sets totals_row_count to 1 or 0).
    #
    # @deprecated Use {#totals_row_count=} instead. Removed in 0.3.0.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def totals_row=(val)
      Deprecation.warn("TableBuilder#totals_row= is deprecated and will be removed in 0.3.0; use totals_row_count= instead.", uplevel: 1)
      @options[:totals_row_count] = val ? 1 : 0
      val
    end

    # Returns the number of header rows in the table (`headerRowCount`), or nil for the default of 1.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def header_row_count
      @options[:header_row_count]
    end

    # Sets the number of header rows in the table (`headerRowCount`, e.g. `0` for a headerless table).
    #
    # @param count [Integer, nil] Non-negative header row count, or nil to clear.
    # @return [Integer, nil]
    # @api public
    #: (Integer? count) -> Integer?
    def header_row_count=(count)
      raise ArgumentError, "header_row_count must be a non-negative Integer, got #{count.inspect}" unless count.nil? || (count.is_a?(Integer) && count >= 0)

      if count.nil?
        @options.delete(:header_row_count)
      else
        @options[:header_row_count] = count
      end
      count
    end

    # Returns whether the table header row is shown (`headerRowCount != 0`).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def header_row_shown?
      @options[:header_row_count] != 0
    end

    # Shows or hides the table header row by setting `header_row_count` to `1` or `0`.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def header_row_shown=(val)
      @options[:header_row_count] = val ? 1 : 0
      val
    end

    # Returns whether the table's totals row is shown (`totalsRowShown`).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def totals_row_shown?
      return (@options[:totals_row_shown] ? true : false) if @options.key?(:totals_row_shown) && !@options[:totals_row_shown].nil?

      rc = @options[:totals_row_count]
      if rc
        rc.positive?
      else
        @options[:totals_row] ? true : false
      end
    end

    # Sets whether the table's totals row is shown (`totalsRowShown`).
    #
    # @param val [Boolean, nil] Whether to show the totals row, or nil to inherit default behavior.
    # @return [Boolean, nil]
    # @api public
    #: (bool? val) -> bool?
    def totals_row_shown=(val)
      if val.nil?
        @options.delete(:totals_row_shown)
        nil
      else
        @options[:totals_row_shown] = val ? true : false
      end
    end

    # Returns whether AutoFilter dropdowns are enabled on the table header row.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def auto_filter?
      @options[:auto_filter] != false
    end

    # Enables or disables AutoFilter dropdowns on the table header row.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def auto_filter=(val)
      @options[:auto_filter] = val ? true : false
    end

    # Returns the table configuration options Hash.
    #
    # @return [Hash{Symbol => Object}]
    # @api private
    #: () -> Hash[Symbol, untyped]
    def to_h
      @options.dup
    end
  end

  # Builder context for configuring data validation rules in block form.
  #
  # @api public
  class DataValidationBuilder
    ALLOWED_KEYS = %i[
      sqref columns rows except_rows list type operator formula1 formula2
      allow_blank hide_drop_down show_drop_down ime_mode show_input_message
      show_error_message error_style error_title error error_message
      prompt_title prompt prompt_message
    ].freeze
    private_constant :ALLOWED_KEYS

    # Initializes a new data validation builder.
    #
    # @param sqref [String, nil] Target cell or range reference.
    # @param opts [Hash] Additional validation properties.
    # @api public
    #: (?String? sqref, **untyped opts) -> void
    def initialize(sqref = nil, **opts)
      validated = DslHelpers.validate_allowed_keywords(opts, allowed: ALLOWED_KEYS, context: "DataValidationBuilder#initialize")
      DslHelpers.send(:normalize_deprecated_dv_options!, validated)
      DslHelpers.validate_enum_fields!(validated, DslHelpers.const_get(:DATA_VALIDATION_ENUMS, false))
      @options = validated
      @options[:sqref] = sqref if sqref
    end

    # Returns the target cell or range reference.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def sqref
      @options[:sqref]
    end

    # Sets the target cell or range reference.
    #
    # @param val [String] Target cell or range reference.
    # @return [String]
    # @api public
    #: (String val) -> String
    def sqref=(val)
      @options[:sqref] = val.to_s
    end

    # Returns the target column selector for this rule.
    #
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: () -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns
      @options[:columns]
    end

    # Sets the target column selector for this rule.
    #
    # @param val [Integer, String, Symbol, Range, Array, nil]
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil val) -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns=(val)
      @options[:columns] = val
    end

    # Returns the target row selector for this rule.
    #
    # @return [Integer, Range, Array, nil]
    # @api public
    #: () -> (Integer | Range[Integer] | Array[Integer] | nil)
    def rows
      @options[:rows]
    end

    # Sets the target row selector for this rule.
    #
    # @param val [Integer, Range, Array, nil]
    # @return [Integer, Range, Array, nil]
    # @api public
    #: (Integer | Range[Integer] | Array[Integer] | nil val) -> (Integer | Range[Integer] | Array[Integer] | nil)
    def rows=(val)
      @options[:rows] = val
    end

    # Returns row indices excluded from this rule.
    #
    # @return [Integer, Range, Array, nil]
    # @api public
    #: () -> (Integer | Range[Integer] | Array[Integer] | nil)
    def except_rows
      @options[:except_rows]
    end

    # Sets row indices excluded from this rule.
    #
    # @param val [Integer, Range, Array, nil]
    # @return [Integer, Range, Array, nil]
    # @api public
    #: (Integer | Range[Integer] | Array[Integer] | nil val) -> (Integer | Range[Integer] | Array[Integer] | nil)
    def except_rows=(val)
      @options[:except_rows] = val
    end

    # Gets the list validation choices.
    #
    # @example
    #   b.list = ["Option1", "Option2"]
    #
    # @return [Array<Object>, nil]
    # @api public
    #: () -> Array[untyped]?
    def list
      @options[:list]
    end

    # Sets the list validation choices.
    #
    # @param val [Array<Object>] Allowed choice items.
    # @return [Array<Object>]
    # @api public
    #: (Array[untyped] val) -> Array[untyped]
    def list=(val)
      @options[:list] = val
    end

    # Returns the validation type (e.g. :list, :whole, :decimal, :date, :custom).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def type
      @options[:type]
    end

    # Sets the validation type.
    #
    # @param val [Symbol, nil] Validation type.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def type=(val)
      @options[:type] = Elements::Enums.normalize_input!(:data_validation_type, val, name: :type)
    end

    # Returns the comparison operator (e.g. :between, :greater_than).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def operator
      @options[:operator]
    end

    # Sets the comparison operator.
    #
    # @param val [Symbol, nil] Comparison operator.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def operator=(val)
      @options[:operator] = Elements::Enums.normalize_input!(:data_validation_operator, val, name: :operator)
    end

    # Returns the primary formula or lower bound expression.
    #
    # @return [String, Numeric, nil]
    # @api public
    #: () -> (String | Numeric | nil)
    def formula1
      @options[:formula1]
    end

    # Sets the primary formula or lower bound expression.
    #
    # @param val [String, Numeric, nil] Primary formula or bound.
    # @return [String, Numeric, nil]
    # @api public
    #: (String | Numeric | nil val) -> (String | Numeric | nil)
    def formula1=(val)
      @options[:formula1] = val
    end

    # Returns the secondary formula or upper bound expression.
    #
    # @return [String, Numeric, nil]
    # @api public
    #: () -> (String | Numeric | nil)
    def formula2
      @options[:formula2]
    end

    # Sets the secondary formula or upper bound expression.
    #
    # @param val [String, Numeric, nil] Secondary formula or upper bound.
    # @return [String, Numeric, nil]
    # @api public
    #: (String | Numeric | nil val) -> (String | Numeric | nil)
    def formula2=(val)
      @options[:formula2] = val
    end

    # Returns whether empty cells are permitted.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def allow_blank?
      @options[:allow_blank] ? true : false
    end

    # Sets whether empty cells are permitted.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def allow_blank=(val)
      @options[:allow_blank] = val ? true : false
    end

    # Returns whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def hide_drop_down?
      @options[:hide_drop_down] || @options[:show_drop_down] ? true : false
    end

    # Sets whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def hide_drop_down=(val)
      @options.delete(:show_drop_down)
      @options[:hide_drop_down] = val ? true : false
    end

    # Returns whether in-cell list dropdown arrows are suppressed (`showDropDown`).
    #
    # @deprecated Use {#hide_drop_down?} instead. Removed in 0.3.0.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_drop_down?
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#show_drop_down? is deprecated and will be removed in 0.3.0; use #hide_drop_down? instead.",
        uplevel: 1
      )
      hide_drop_down?
    end

    # Sets whether in-cell list dropdown arrows are suppressed (`showDropDown`).
    #
    # @deprecated Use {#hide_drop_down=} instead. Removed in 0.3.0.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_drop_down=(val)
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#show_drop_down= is deprecated and will be removed in 0.3.0; use #hide_drop_down= instead.",
        uplevel: 1
      )
      self.hide_drop_down = val
    end

    # Returns the IME input mode (e.g. :hiragana, :off).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def ime_mode
      @options[:ime_mode]
    end

    # Sets the IME input mode (`imeMode`).
    #
    # @param val [Symbol, nil] IME input mode.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def ime_mode=(val)
      @options[:ime_mode] = Elements::Enums.normalize_input!(:data_validation_ime_mode, val, name: :ime_mode)
    end

    # Returns whether the input prompt tooltip is shown when selected.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_input_message?
      @options[:show_input_message] ? true : false
    end

    # Sets whether the input prompt tooltip is shown when selected.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_input_message=(val)
      @options[:show_input_message] = val ? true : false
    end

    # Returns whether the error alert dialog is shown on invalid input.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_error_message?
      @options[:show_error_message] ? true : false
    end

    # Sets whether the error alert dialog is shown on invalid input.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_error_message=(val)
      @options[:show_error_message] = val ? true : false
    end

    # Returns the error alert dialog title.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def error_title
      @options[:error_title]
    end

    # Sets the error alert dialog title.
    #
    # @param val [String] Error dialog title.
    # @return [String]
    # @api public
    #: (String val) -> String
    def error_title=(val)
      @options[:error_title] = val.to_s
    end

    # Returns the error alert dialog message body (canonical name matching {Elements::DataValidation#error}).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def error
      @options[:error]
    end

    # Sets the error alert dialog message body.
    #
    # @param val [String] Error dialog message body.
    # @return [String]
    # @api public
    #: (String val) -> String
    def error=(val)
      @options[:error] = val.to_s
    end

    # Returns the error alert dialog message body.
    #
    # @deprecated Use {#error} instead. Removed in 0.3.0.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def error_message
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#error_message is deprecated and will be removed in 0.3.0; use #error instead.",
        uplevel: 1
      )
      @options[:error]
    end

    # Sets the error alert dialog message body.
    #
    # @deprecated Use {#error=} instead. Removed in 0.3.0.
    # @param val [String] Error dialog message body.
    # @return [String]
    # @api public
    #: (String val) -> String
    def error_message=(val)
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#error_message= is deprecated and will be removed in 0.3.0; use #error= instead.",
        uplevel: 1
      )
      @options[:error] = val.to_s
    end

    # Returns the input prompt tooltip title.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def prompt_title
      @options[:prompt_title]
    end

    # Sets the input prompt tooltip title.
    #
    # @param val [String] Prompt tooltip title.
    # @return [String]
    # @api public
    #: (String val) -> String
    def prompt_title=(val)
      @options[:prompt_title] = val.to_s
    end

    # Returns the input prompt tooltip body text (canonical name matching {Elements::DataValidation#prompt}).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def prompt
      @options[:prompt]
    end

    # Sets the input prompt tooltip body text.
    #
    # @param val [String] Prompt tooltip body text.
    # @return [String]
    # @api public
    #: (String val) -> String
    def prompt=(val)
      @options[:prompt] = val.to_s
    end

    # Returns the input prompt tooltip body text.
    #
    # @deprecated Use {#prompt} instead. Removed in 0.3.0.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def prompt_message
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#prompt_message is deprecated and will be removed in 0.3.0; use #prompt instead.",
        uplevel: 1
      )
      @options[:prompt]
    end

    # Sets the input prompt tooltip body text.
    #
    # @deprecated Use {#prompt=} instead. Removed in 0.3.0.
    # @param val [String] Prompt tooltip body text.
    # @return [String]
    # @api public
    #: (String val) -> String
    def prompt_message=(val)
      Xlsxrb::Deprecation.warn(
        "DataValidationBuilder#prompt_message= is deprecated and will be removed in 0.3.0; use #prompt= instead.",
        uplevel: 1
      )
      @options[:prompt] = val.to_s
    end

    # Returns the error alert icon style (:stop, :warning, or :information).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def error_style
      @options[:error_style]
    end

    # Sets the error alert icon style.
    #
    # @param val [Symbol, nil] Error alert icon style.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def error_style=(val)
      @options[:error_style] = Elements::Enums.normalize_input!(:data_validation_error_style, val, name: :error_style)
    end

    # Returns the data validation configuration options Hash.
    #
    # @return [Hash{Symbol => Object}]
    # @api private
    #: () -> Hash[Symbol, untyped]
    def to_h
      @options.dup
    end
  end

  # Builder context for configuring conditional formatting rules in block form.
  #
  # @api public
  class ConditionalFormatBuilder
    # Initializes a new conditional format builder.
    #
    # @param sqref [String, nil] Target cell or range reference.
    # @param opts [Hash] Additional conditional formatting properties.
    # @api public
    #: (?String? sqref, **untyped opts) -> void
    def initialize(sqref = nil, **opts)
      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::CONDITIONAL_FORMAT_KEYS, context: "ConditionalFormatBuilder")
      unless validated.empty?
        DslHelpers.validate_enum_fields!(validated, { type: :cf_type, operator: :cf_operator, time_period: :cf_time_period, icon_style: :cf_icon_set })
        DslHelpers.validate_font_fill_enums!(validated)
      end
      @options = validated
      @options[:sqref] = sqref if sqref
    end

    # Returns the target cell or range reference.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def sqref
      @options[:sqref]
    end

    # Sets the target cell or range reference.
    #
    # @param val [String] Target cell or range reference.
    # @return [String]
    # @api public
    #: (String val) -> String
    def sqref=(val)
      @options[:sqref] = val.to_s
    end

    # Returns the target column selector for this rule.
    #
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: () -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns
      @options[:columns]
    end

    # Sets the target column selector for this rule.
    #
    # @param val [Integer, String, Symbol, Range, Array, nil]
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil val) -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns=(val)
      @options[:columns] = val
    end

    # Returns the target row selector for this rule.
    #
    # @return [Integer, Range, Array, nil]
    # @api public
    #: () -> (Integer | Range[Integer] | Array[Integer] | nil)
    def rows
      @options[:rows]
    end

    # Sets the target row selector for this rule.
    #
    # @param val [Integer, Range, Array, nil]
    # @return [Integer, Range, Array, nil]
    # @api public
    #: (Integer | Range[Integer] | Array[Integer] | nil val) -> (Integer | Range[Integer] | Array[Integer] | nil)
    def rows=(val)
      @options[:rows] = val
    end

    # Returns row indices excluded from this rule.
    #
    # @return [Integer, Range, Array, nil]
    # @api public
    #: () -> (Integer | Range[Integer] | Array[Integer] | nil)
    def except_rows
      @options[:except_rows]
    end

    # Sets row indices excluded from this rule.
    #
    # @param val [Integer, Range, Array, nil]
    # @return [Integer, Range, Array, nil]
    # @api public
    #: (Integer | Range[Integer] | Array[Integer] | nil val) -> (Integer | Range[Integer] | Array[Integer] | nil)
    def except_rows=(val)
      @options[:except_rows] = val
    end

    # Returns the conditional formatting rule type (e.g. :cell_is, :color_scale, :data_bar, :icon_set).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def type
      @options[:type]
    end

    # Sets the conditional formatting rule type.
    #
    # @param val [Symbol, nil] Rule type.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def type=(val)
      @options[:type] = Elements::Enums.normalize_input!(:cf_type, val, name: :type)
    end

    # Returns the comparison operator (e.g. :greater_than, :between, :contains_text).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def operator
      @options[:operator]
    end

    # Sets the comparison operator.
    #
    # @param val [Symbol, nil] Comparison operator.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def operator=(val)
      @options[:operator] = Elements::Enums.normalize_input!(:cf_operator, val, name: :operator)
    end

    # Returns the formula or operand expression(s) for the rule.
    #
    # @return [String, Numeric, Array<String, Numeric>, nil]
    # @api public
    #: () -> (String | Numeric | Array[String | Numeric] | nil)
    def formula
      @options[:formula]
    end

    # Sets the formula or operand expression(s) for the rule.
    #
    # @param val [String, Numeric, Array<String, Numeric>, nil] Formula expression(s).
    # @return [String, Numeric, Array<String, Numeric>, nil]
    # @api public
    #: (String | Numeric | Array[String | Numeric] | nil val) -> (String | Numeric | Array[String | Numeric] | nil)
    def formula=(val)
      @options[:formula] = val
    end

    # Returns the font styling options Hash for matching cells.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def font
      @options[:font]
    end

    # Sets the font styling options Hash for matching cells.
    #
    # @param val [Hash{Symbol => Object}, nil] Font styling options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def font=(val)
      @options[:font] = val
    end

    # Returns the fill styling options Hash for matching cells.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def fill
      @options[:fill]
    end

    # Sets the fill styling options Hash for matching cells.
    #
    # @param val [Hash{Symbol => Object}, nil] Fill styling options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def fill=(val)
      @options[:fill] = val
    end

    # Returns the background fill color for matching cells.
    #
    # @return [String, Symbol, nil]
    # @api public
    #: () -> (String | Symbol | nil)
    def fill_color
      @options[:fill_color]
    end

    # Sets the background fill color for matching cells.
    #
    # @param val [String, Symbol, nil] Fill color.
    # @return [String, Symbol, nil]
    # @api public
    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def fill_color=(val)
      @options[:fill_color] = val
    end

    # Returns the font color for matching cells.
    #
    # @return [String, Symbol, nil]
    # @api public
    #: () -> (String | Symbol | nil)
    def font_color
      @options[:font_color]
    end

    # Sets the font color for matching cells.
    #
    # @param val [String, Symbol, nil] Font color.
    # @return [String, Symbol, nil]
    # @api public
    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def font_color=(val)
      @options[:font_color] = val
    end

    # Returns whether matching cells use bold text.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def bold?
      @options[:bold] ? true : false
    end

    # Sets whether matching cells use bold text.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def bold=(val)
      @options[:bold] = val ? true : false
    end

    # Returns whether matching cells use italic text.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def italic?
      @options[:italic] ? true : false
    end

    # Sets whether matching cells use italic text.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def italic=(val)
      @options[:italic] = val ? true : false
    end

    # Returns the underline style for matching cells.
    #
    # @return [Symbol, Boolean, nil]
    # @api public
    #: () -> (Symbol | bool | nil)
    def underline
      @options[:underline]
    end

    # Sets the underline style for matching cells.
    #
    # @param val [Symbol, Boolean, nil] Underline style.
    # @return [Symbol, Boolean, nil]
    # @api public
    #: (Symbol | bool | nil val) -> (Symbol | bool | nil)
    def underline=(val)
      @options[:underline] = if [true, false, nil].include?(val)
                               val
                             else
                               Elements::Enums.normalize_input!(:underline, val, name: :underline)
                             end
    end

    # Returns the font family name for matching cells.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def font_name
      @options[:font_name]
    end

    # Sets the font family name for matching cells.
    #
    # @param val [String] Font family name.
    # @return [String]
    # @api public
    #: (String val) -> String
    def font_name=(val)
      @options[:font_name] = val.to_s
    end

    # Returns the font size in points for matching cells.
    #
    # @return [Numeric, nil]
    # @api public
    #: () -> Numeric?
    def font_size
      @options[:font_size]
    end

    # Sets the font size in points for matching cells.
    #
    # @param val [Numeric, nil] Font size in points.
    # @return [Numeric, nil]
    # @api public
    #: (Numeric? val) -> Numeric?
    def font_size=(val)
      @options[:font_size] = val
    end

    # Returns whether evaluation stops after this rule matches.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def stop_if_true?
      @options[:stop_if_true] ? true : false
    end

    # Sets whether evaluation stops after this rule matches.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def stop_if_true=(val)
      @options[:stop_if_true] = val ? true : false
    end

    # Returns whether this rule applies to a PivotTable (`pivot`).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def pivot?
      @options[:pivot] ? true : false
    end

    # Sets whether this rule applies to a PivotTable (`pivot`).
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def pivot=(val)
      @options[:pivot] = val ? true : false
    end

    # Returns the evaluation priority of the rule (lower values take precedence).
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def priority
      @options[:priority]
    end

    # Sets the evaluation priority of the rule.
    #
    # @param val [Integer] Rule priority.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def priority=(val)
      @options[:priority] = val.to_i
    end

    # Returns whether an :above_average rule matches values above the average (ECMA-376 default: true).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def above_average?
      return @options[:above_average] ? true : false unless @options[:type] == :above_average

      @options[:above_average] != false
    end

    # Sets whether an :above_average rule matches values above the average.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def above_average=(val)
      @options[:above_average] = val ? true : false
    end

    # Returns whether an :above_average rule includes values equal to the average.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def equal_average?
      @options[:equal_average] ? true : false
    end

    # Sets whether an :above_average rule includes values equal to the average.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def equal_average=(val)
      @options[:equal_average] = val ? true : false
    end

    # Returns the number of standard deviations from the mean for :above_average rules.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def std_dev
      @options[:std_dev]
    end

    # Sets the number of standard deviations from the mean for :above_average rules.
    #
    # @param val [Integer] Standard deviation count.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def std_dev=(val)
      @options[:std_dev] = val.to_i
    end

    # Returns the N value for :top10 rules.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def rank
      @options[:rank]
    end

    # Sets the N value for :top10 rules.
    #
    # @param val [Integer] Rank count.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def rank=(val)
      @options[:rank] = val.to_i
    end

    # Returns whether the :top10 rank is interpreted as a percentage.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def percent?
      @options[:percent] ? true : false
    end

    # Sets whether the :top10 rank is interpreted as a percentage.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def percent=(val)
      @options[:percent] = val ? true : false
    end

    # Returns whether a :top10 rule selects the bottom values instead of the top values.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def bottom?
      @options[:bottom] ? true : false
    end

    # Sets whether a :top10 rule selects the bottom values.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def bottom=(val)
      @options[:bottom] = val ? true : false
    end

    # Returns the target text pattern for text-matching rules.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def text
      @options[:text]
    end

    # Sets the target text pattern for text-matching rules.
    #
    # @param val [String] Target text substring.
    # @return [String]
    # @api public
    #: (String val) -> String
    def text=(val)
      @options[:text] = val.to_s
    end

    # Returns the time period constant for :time_period rules.
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def time_period
      @options[:time_period]
    end

    # Sets the time period constant for :time_period rules.
    #
    # @param val [Symbol, nil] Time period key.
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def time_period=(val)
      @options[:time_period] = Elements::Enums.normalize_input!(:cf_time_period, val, name: :time_period)
    end

    # Returns the color scale configuration Hash.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def color_scale
      @options[:color_scale]
    end

    # Sets the color scale configuration Hash.
    #
    # @param val [Hash{Symbol => Object}, nil] Color scale options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def color_scale=(val)
      @options[:color_scale] = val
    end

    # Returns the color scale color stops array shorthand (`colors:`).
    #
    # @return [Array<String, Hash{Symbol => Object}>, nil]
    # @api public
    #: () -> Array[String | Hash[Symbol, untyped]]?
    def colors
      @options[:colors]
    end

    # Sets the color scale color stops array shorthand (`colors:`).
    #
    # @param val [Array<String, Hash{Symbol => Object}>, nil] Color stops.
    # @return [Array<String, Hash{Symbol => Object}>, nil]
    # @api public
    #: (Array[String | Hash[Symbol, untyped]]? val) -> Array[String | Hash[Symbol, untyped]]?
    def colors=(val)
      @options[:colors] = val
    end

    # Returns the data bar configuration Hash.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def data_bar
      @options[:data_bar]
    end

    # Sets the data bar configuration Hash.
    #
    # @param val [Hash{Symbol => Object}, nil] Data bar options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def data_bar=(val)
      @options[:data_bar] = val
    end

    # Returns the data bar fill color shorthand (`color:`).
    #
    # @return [String, Hash{Symbol => Object}, nil]
    # @api public
    #: () -> (String | Hash[Symbol, untyped] | nil)
    def color
      @options[:color]
    end

    # Sets the data bar fill color shorthand (`color:`).
    #
    # @param val [String, Hash{Symbol => Object}, nil] Color value or color hash.
    # @return [String, Hash{Symbol => Object}, nil]
    # @api public
    #: (String | Hash[Symbol, untyped] | nil val) -> (String | Hash[Symbol, untyped] | nil)
    def color=(val)
      @options[:color] = val
    end

    # Returns the icon set configuration Hash.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def icon_set
      @options[:icon_set]
    end

    # Sets the icon set configuration Hash.
    #
    # @param val [Hash{Symbol => Object}, nil] Icon set options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def icon_set=(val)
      @options[:icon_set] = val
    end

    # Returns the icon set preset style shorthand (`icon_style:`).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def icon_style
      @options[:icon_style]
    end

    # Sets the icon set preset style shorthand (`icon_style:`).
    #
    # @param val [Symbol, nil] Icon set style (e.g. :three_arrows, :four_arrows).
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? val) -> Symbol?
    def icon_style=(val)
      @options[:icon_style] = Elements::Enums.normalize_input!(:cf_icon_set, val, name: :icon_style)
    end

    # Returns the differential formatting options Hash (`dxf`).
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def dxf
      @options[:dxf]
    end

    # Sets the differential formatting options Hash (`dxf`).
    #
    # @param val [Hash{Symbol => Object}, nil] Differential format options.
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: (Hash[Symbol, untyped]? val) -> Hash[Symbol, untyped]?
    def dxf=(val)
      @options[:dxf] = val
    end

    # Gets the differential format identifier (dxfId).
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def dxf_id
      @options[:dxf_id]
    end

    # Sets the differential format identifier (dxfId).
    #
    # @param val [Integer] Differential format ID.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def dxf_id=(val)
      @options[:dxf_id] = val.to_i
    end

    # Returns the conditional formatting configuration options Hash.
    #
    # @return [Hash{Symbol => Object}]
    # @api private
    #: () -> Hash[Symbol, untyped]
    def to_h
      @options.dup
    end
  end
end
