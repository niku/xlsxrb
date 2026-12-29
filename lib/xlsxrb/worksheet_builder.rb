# frozen_string_literal: true

# rbs_inline: enabled

require_relative "dsl_helpers"

module Xlsxrb
  # DSL context for building a single in-memory worksheet in {Xlsxrb.build}.
  #
  # The sheet can be configured and given rows until the block given to {Xlsxrb.build} has ended,
  # also after its own sheet block. Once the workbook is built, every method that configures the
  # sheet or adds to it raises {Xlsxrb::Error}; the methods that only report its state still work.
  #
  # @api public
  class WorksheetBuilder
    # @param name [String] The worksheet name.
    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel limits.
    # @param state [Symbol] Sheet visibility state (:visible, :hidden, or :very_hidden).
    # @param style_log [StyleLog] When the workbook's styles are defined (internal).
    # @param existing_defined_names [Array<Hash>] The defined names of the workbook, which
    #   the sheet adds its own to (internal).
    # @param defined_name_keys [Hash] The keys of those names, as {DslHelpers.defined_name_key!} returns them (internal).
    # @param sheet_rows [Proc, nil] Returns the values of a row of another sheet of the workbook (internal).
    #: (String name, ?strict_excel_mode: bool, ?state: Symbol, ?style_log: StyleLog, ?seen_table_names: Hash[String, bool], ?seen_table_display_names: Hash[String, bool], ?existing_defined_names: Array[untyped], ?defined_name_keys: Hash[[String, String?], bool], ?sheet_rows: Proc?) -> void
    def initialize(name, strict_excel_mode: true, state: :visible, style_log: StyleLog.new, seen_table_names: {}, seen_table_display_names: {}, existing_defined_names: [], defined_name_keys: {}, sheet_rows: nil)
      @name = Elements.frozen_value(name)
      @sheet_rows = sheet_rows
      @style_log = style_log
      @seen_table_names = seen_table_names
      @seen_table_display_names = seen_table_display_names
      @column_style_clocks = {} # { column index => style log clock when its style was set }
      @strict_excel_mode = strict_excel_mode
      @state = state ? state.to_sym : :visible
      @next_row_index = 0
      @rows = []
      @columns = []
      @charts = []
      @styles = {} # { style_name => StyleBuilder }
      @inline_styles = {} # { options of a row or a column style given as a Hash => [the same options, StyleBuilder] }
      @style_index_map = {} # { style_name => xf_index } (populated at build time)
      @hyperlinks = []
      @auto_filter = nil
      @filter_columns = {}
      @filter_letters = {} #: Hash[Integer, String]
      @sort_state = nil
      @data_validations = []
      @conditional_formats = []
      @tables = []
      @comments = []
      @commented_cells = {} #: Hash[String, Array[untyped]]
      @threads = {} #: Hash[String, bool]
      @linked_cells = {} #: Hash[String, bool]
      @shared_formulas = {} #: Hash[untyped, bool]
      @threaded_comments = []
      @sparkline_groups = []
      @merge_cells_ranges = []
      @merge_index = DslHelpers::MergeRangeIndex.new
      @table_index = DslHelpers::MergeRangeIndex.new
      @settings = DslHelpers::Settings.new # The settings given so far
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
      @protected_names = Set.new #: Set[String]
      @cell_watches = []
      @ignored_errors = []
      @phonetic_properties = nil
      @sheet_calc_pr = nil
      @background_image = nil
      @header_footer_images = []
      @print_area = nil
      @print_titles = nil
      @defined_names = existing_defined_names
      @defined_name_keys = defined_name_keys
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

    # The defined names of the workbook, which include those added through this sheet.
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
    # @return [nil] Configure the style with options or in the block.
    # @api public
    #: (String | Symbol name, **untyped opts) ?{ (StyleBuilder) -> void } -> nil
    def style(name, **opts)
      check_open!
      style_name = DslHelpers.given_name("the name of a style", name)
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      ExcelInput.check_style(style_builder) if @strict_excel_mode
      DslHelpers.warn_replaced_style(style_name, @style_log.last(style_name), style_builder)
      @styles[style_name] = style_builder
      @style_log.record(style_name, style_builder)
      nil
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
    # @param height [Float, Integer, nil] The row height in points (0 to 409.5).
    # @param hidden [Boolean] Whether the row is hidden.
    # @param custom_height [Boolean, nil] Whether the height is kept when the cells change; false lets the spreadsheet fit it to them. If nil,
    #   a given height is kept.
    # @param outline_level [Integer, nil] Grouping/outline hierarchy level.
    # @param collapsed [Boolean] Whether the row is collapsed.
    # @return [void]
    # @raise [ArgumentError] If +values+ cannot be read as the cells of a row, as +nil+ cannot,
    #   or if limits are exceeded when strict_excel_mode is enabled.
    # @api public
    #: (Array[untyped] | Hash[untyped, untyped] values, ?cell_styles: untyped, ?row_style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool?, ?collapsed: bool, ?outline_level: Integer | nil) -> void
    def row(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, custom_height: nil, collapsed: false, outline_level: nil)
      check_open!
      DslHelpers.check_row_values!(values, DslHelpers::BUILT_ROW_READERS) unless values.is_a?(Array) || values.is_a?(Hash)
      # Most rows give none of these options, so the check is skipped for them.
      options_given = height || hidden || custom_height || collapsed || outline_level
      Elements::AttributeTypes.check!(Elements::Row, { height: height, hidden: hidden, custom_height: custom_height, collapsed: collapsed, outline_level: outline_level }) if options_given
      row_index = @next_row_index
      DslHelpers.validate_row_bounds!(row_index, height, strict_excel_mode: @strict_excel_mode)
      known_formulas = @shared_formulas.size

      pending = @pending_row_attributes[row_index] || {}
      outline_level ||= @current_row_outline_level || pending[:outline_level]
      collapsed = @current_row_collapsed || pending[:collapsed] if !collapsed && (@current_row_collapsed || pending[:collapsed])
      hidden = @current_row_hidden || pending[:hidden] if !hidden && (@current_row_hidden || pending[:hidden])
      height ||= pending[:height]

      values = DslHelpers.normalize_row_values(values)
      cell_styles = DslHelpers.normalize_row_styles(cell_styles)
      row_style = given_style(:row_style, row_style, "row") unless row_style.nil?
      DslHelpers.check_style_value(:cell_styles, cell_styles, "row") unless cell_styles.nil? || cell_styles.is_a?(Array)
      # The row is kept as given until the workbook resolves its styles, so it must not
      # change with the caller's arrays. Each array is copied once, when first needed.
      values_copied = false
      styles_copied = false

      # Auto-detect Date / Time for built-in styles
      values.each_with_index do |val, idx|
        cell_style = cell_styles.is_a?(Array) ? cell_styles[idx] : cell_styles
        given = val
        val = val.cached_value if val.is_a?(Elements::Formula)

        if val.is_a?(Date) && !val.is_a?(DateTime) && cell_style.nil?
          auto_style = inherited_date_style(row_style, idx)
          unless auto_style
            style("__xlsxrb_date", number_format: "yyyy-mm-dd") unless @styles.key?("__xlsxrb_date")
            auto_style = "__xlsxrb_date"
          end
        elsif val.is_a?(Time) || val.is_a?(DateTime)
          # A value that claims to be a Time without being one, such as
          # ActiveSupport::TimeWithZone, is kept as a Time with the same wall clock.
          unless Time === val || val.is_a?(DateTime) || !given.equal?(val) # rubocop:disable Style/CaseEquality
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

      col_index = 0
      while col_index < max_len
        val = col_index < values.size ? values[col_index] : nil
        supported = val.nil? || val.is_a?(String) || val.is_a?(Integer) || (val.is_a?(Numeric) && Elements::Cell.valid_number?(val)) || val.is_a?(TrueClass) || val.is_a?(FalseClass) || val.is_a?(Date) || val.is_a?(Time) || val.is_a?(Elements::Formula) || val.is_a?(Elements::RichText) || val.is_a?(Elements::CellError)
        raise DslHelpers.unsupported_cell_value(val, "#{Elements::Cell._column_letter(col_index)}#{row_index + 1}") unless supported

        if val.is_a?(String) && !val.encoding.equal?(Encoding::UTF_8) && !val.ascii_only?
          unless values_copied
            values = values.dup
            values_copied = true
          end
          val = values[col_index] = Ooxml::Utils.utf8_text(val)
        end

        case val
        when String
          DslHelpers.check_cell_text_encoding!(val) unless val.valid_encoding?
          unless val.frozen?
            # The text as it is now, because the caller may fill the same String again for the next row.
            unless values_copied
              values = values.dup
              values_copied = true
            end
            values[col_index] = val.dup.freeze
          end
        when Numeric
          ExcelInput.check_number(val) if @strict_excel_mode && (val > DslHelpers::SMALL_NUMBER || val < -DslHelpers::SMALL_NUMBER)
        when Date, Time
          Ooxml::Utils.check_date!(val)
        end

        # See: https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3
        DslHelpers.check_cell_text_length!(val) if @strict_excel_mode && val.is_a?(String) && val.bytesize > DslHelpers::MAX_CELL_TEXT_LENGTH

        ExcelInput.check_formula(val, @shared_formulas, [row_index, col_index]) if @strict_excel_mode && val.is_a?(Elements::Formula)
        ExcelInput.check_rich_text(val, "#{Elements::Cell._column_letter(col_index)}#{row_index + 1}") if @strict_excel_mode && val.is_a?(Elements::RichText)

        if style_lookup
          style_name = col_index < cell_styles.size ? cell_styles[col_index] : nil
          if style_name.is_a?(Hash)
            inline_name = "__inline_#{style_name.hash}"
            style(inline_name, **style_name) unless @styles.key?(inline_name)
            unless styles_copied
              cell_styles = cell_styles.dup
              styles_copied = true
            end
            cell_styles[col_index] = inline_name
          elsif !style_name.nil?
            DslHelpers.check_style_value(:cell_styles, style_name, "row")
          end
        end
        col_index += 1
      end

      values = values.dup unless values_copied || values.frozen?
      cell_styles = cell_styles.dup if style_lookup && !styles_copied && !cell_styles.frozen?
      # The height is kept as the Float that a file gives for it, as the width of a column is.
      @rows << PendingRow.new(row_index, values, cell_styles, max_len, height&.to_f, hidden,
                              custom_height.nil? ? !height.nil? : custom_height, collapsed, outline_level, row_style, @style_log.clock)
      # A row that raises leaves nothing, and the next one takes its place.
      @pending_row_attributes.delete(row_index)
      @next_row_index += 1
      known_formulas = nil
      nil
    rescue ArgumentError => e
      raise DslHelpers.error_in_cell(e, row_index, col_index)
    ensure
      ExcelInput.forget_formulas(@shared_formulas, known_formulas) if known_formulas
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
      check_open!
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
    # @param column_style [Integer, Symbol, String, Hash, nil] The style of the column: the name of a style, a Hash of a style, or the index of a cell format.
    # @param style [Integer, Symbol, String, Hash, nil] Deprecated; rejected in 0.4.0. Use +column_style:+.
    # @return [void]
    # @raise [ArgumentError] If width exceeds 256 in strict mode, or if both +column_style:+ and +style:+ are given.
    # @api public
    #: (Integer | String | Symbol | Range[Integer | String | Symbol] | Array[Integer | String | Symbol] index, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool?, ?outline_level: Integer | nil, ?collapsed: bool, ?style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?best_fit: bool, ?column_style: (Integer | Symbol | String | Hash[Symbol, untyped])?) -> void
    def column(index, width: nil, hidden: false, custom_width: nil, outline_level: nil, collapsed: false, style: nil, best_fit: false, column_style: nil)
      check_open!
      style = DslHelpers.column_style(column_style, style, "column")
      style = given_style(:column_style, style, "column") unless style.nil?
      Elements::AttributeTypes.check!(Elements::Column, { width: width, hidden: hidden, custom_width: custom_width, outline_level: outline_level, collapsed: collapsed, best_fit: best_fit })
      DslHelpers.warn_unwritten_value("column custom_width: true is not written without width:") if custom_width && width.nil?
      raise ArgumentError, "Column width #{width} must be between 0 and 256 characters (Excel limitation)" if @strict_excel_mode && width && (width.negative? || width > 256)

      indexes = DslHelpers.normalize_column_indices(index)
      ExcelInput.check_columns(indexes) if @strict_excel_mode
      indexes.each do |idx|
        @column_style_clocks[idx] = @style_log.clock unless style.nil?
        norm_width = width&.to_f
        position = @columns.bsearch_index { |column| column.index >= idx } || @columns.size
        prev = @columns[position]
        if prev&.index == idx
          new_width = norm_width.nil? ? prev.width : norm_width
          new_custom_width = custom_width.nil? ? !width.nil? || prev.custom_width? : custom_width
          new_hidden = hidden || prev.hidden?
          new_outline = outline_level.nil? ? prev.outline_level : outline_level
          new_style = style.nil? ? prev.style_index : style
          unmapped = prev.unmapped_data ? prev.unmapped_data.dup : {}
          new_collapsed = collapsed || prev.collapsed? || (prev.unmapped_data&.[](:collapsed) ? true : false)
          new_best_fit = best_fit || prev.best_fit? || (prev.unmapped_data&.[](:best_fit) ? true : false)
          unmapped[:collapsed] = true if new_collapsed
          unmapped[:best_fit] = true if new_best_fit
          @columns[position] = Elements::Column.new(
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
          added = Elements::Column.new(
            index: idx,
            width: norm_width,
            hidden: hidden,
            custom_width: custom_width,
            outline_level: outline_level,
            style_index: style,
            best_fit: best_fit ? true : false,
            collapsed: collapsed ? true : false,
            unmapped_data: unmapped
          )
          @columns.insert(position, added)
        end
      end
      nil
    end

    # Returns column configurations defined for this worksheet.
    #
    # @return [Array<Elements::Column>]
    # @api public
    #: () -> Array[Elements::Column]
    def columns
      @columns.map { |c| c.is_a?(Elements::Column) ? c : Elements::Column.new(**c) }.freeze
    end

    # Groups multiple columns together with outline hierarchy.
    #
    # @example Group columns B through D
    #   sheet.group_columns("B".."D", outline_level: 1)
    #
    # @example A group that is collapsed: its columns are hidden, and the column after it says so
    #   sheet.group_columns(1..3, outline_level: 1, hidden: true)
    #   sheet.column(4, collapsed: true)
    #
    # @param index [Integer, String, Range, Array] Column index (0-based), letter, range, or array.
    # @param outline_level [Integer] Outline level of the group (1 to 7), 1 by default.
    # @param level [Integer] Deprecated; rejected in 0.4.0. Use +outline_level:+.
    # @param collapsed [Boolean] Whether the columns are marked as the summary of a collapsed group one level deeper.
    #   It hides no columns until 0.4.0, which it warns about: +hidden:+ does.
    # @param hidden [Boolean] Whether the columns are hidden.
    # @param width [Float, Integer, nil] Optional column width.
    # @param column_style [Integer, Symbol, String, Hash, nil] Optional style of the columns, as {#column} takes it.
    # @param style [Integer, Symbol, String, Hash, nil] Deprecated; rejected in 0.4.0. Use +column_style:+.
    # @return [void]
    # @api public
    #: (Integer | String | Range[Integer | String] | Array[Integer | String] index, ?outline_level: Integer?, ?level: Integer?, ?collapsed: bool, ?hidden: bool, ?width: Float | Integer | nil, ?style: untyped, ?column_style: untyped) -> void
    def group_columns(index, outline_level: DslHelpers::OMITTED, level: DslHelpers::OMITTED, collapsed: false, hidden: false, width: nil, style: nil, column_style: nil)
      check_open!
      style = DslHelpers.column_style(column_style, style, "group_columns")
      DslHelpers.warn_collapsed_group(collapsed, hidden, "columns")
      column(index, outline_level: DslHelpers.group_outline_level(outline_level, level, "group_columns"), collapsed: collapsed, hidden: hidden, width: width, column_style: style)
    end

    # Groups multiple rows with outline hierarchy, either by range or with a block.
    #
    # @example Group rows with a block
    #   sheet.group_rows(outline_level: 1) do
    #     sheet.row(["Item 1"])
    #     sheet.row(["Item 2"])
    #   end
    #   sheet.row(["Subtotal"])
    #
    # @example A group that is collapsed: its rows are hidden, and the row after it says so
    #   sheet.group_rows(outline_level: 1, hidden: true) do
    #     sheet.row(["Item 1"])
    #     sheet.row(["Item 2"])
    #   end
    #   sheet.row(["Subtotal"], collapsed: true)
    #
    # @example Group rows by 0-based range
    #   sheet.group_rows(1..3, outline_level: 1)
    #
    # @param rows [Range, Array, Integer, nil] 0-based row index or range.
    # @param outline_level [Integer] Outline level of the group (1 to 7), 1 by default.
    # @param level [Integer] Deprecated; rejected in 0.4.0. Use +outline_level:+.
    # @param collapsed [Boolean] Whether the rows are marked as the summary of a collapsed group one level deeper.
    #   It hides no rows until 0.4.0, which it warns about: +hidden:+ does.
    # @param hidden [Boolean] Whether the rows are hidden. The rows of a group in the block of a hidden one are hidden too.
    # @yield Optional block executed with active group outline settings.
    # @return [void]
    # @api public
    #: (?untyped rows, ?outline_level: Integer?, ?level: Integer?, ?collapsed: bool, ?hidden: bool) ?{ (self) -> void } -> void
    def group_rows(rows = nil, outline_level: DslHelpers::OMITTED, level: DslHelpers::OMITTED, collapsed: false, hidden: false)
      check_open!
      outline_level = DslHelpers.group_outline_level(outline_level, level, "group_rows")
      Elements::AttributeTypes.check!(Elements::Row, { outline_level: outline_level, collapsed: collapsed, hidden: hidden })
      DslHelpers.warn_collapsed_group(collapsed, hidden || (block_given? && @current_row_hidden), "rows")
      if block_given?
        DslHelpers.warn_unwritten_value("group_rows with a block groups the rows written in it, and #{rows.inspect} is ignored") unless rows.nil?
        prev_level = @current_row_outline_level
        prev_collapsed = @current_row_collapsed
        prev_hidden = @current_row_hidden
        @current_row_outline_level = outline_level
        @current_row_collapsed = collapsed
        # The rows of a group in a hidden group are hidden with it.
        @current_row_hidden = hidden || prev_hidden
        begin
          yield(self)
        ensure
          @current_row_outline_level = prev_level
          @current_row_collapsed = prev_collapsed
          @current_row_hidden = prev_hidden
        end
      elsif rows
        row_indices = case rows
                      when Range
                        raise ArgumentError, "group_rows takes a range with an end, got #{rows.inspect}" if rows.end.nil?

                        DslHelpers.row_run(rows, "group_rows").to_a
                      when Array then DslHelpers.row_runs(rows, "group_rows").flat_map { |run| [*run] }
                      else [DslHelpers.grouped_row(rows)]
                      end
        DslHelpers.rows_of_sheet(row_indices, "group_rows").each do |idx|
          existing_idx = @rows.bsearch_index { |row| row.index >= idx }
          existing_row = @rows[existing_idx] if existing_idx
          if existing_idx && existing_row&.index == idx
            @rows[existing_idx] = existing_row.with_outline(
              hidden: hidden || existing_row.hidden,
              collapsed: collapsed || existing_row.collapsed,
              outline_level: outline_level
            )
          else
            @pending_row_attributes[idx] = { outline_level: outline_level, collapsed: collapsed, hidden: hidden }
          end
        end
      else
        DslHelpers.warn_unwritten_value("group_rows groups no rows; give it a block that writes them, or their 0-based indexes")
      end
      nil
    end

    # Configures or queries worksheet-level outline and grouping view properties.
    #
    # When called with no arguments, returns the outline properties as an {Elements::OutlineProperties}.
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
    # @return [Elements::OutlineProperties, void]
    # @api public
    #: () -> Elements::OutlineProperties
    #: (?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?, ?apply_styles: bool?, **untyped opts) -> void
    def outline_properties(summary_below: nil, summary_right: nil, show_outline_symbols: nil, apply_styles: nil, **opts)
      return Elements::OutlineProperties.new(**(@sheet_properties[:outline_properties] || {}), **@sheet_properties.slice(*DslHelpers::OUTLINE_PROPERTY_KEYS)) if summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      check_open!
      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      props = (@sheet_properties[:outline_properties] || {}).dup
      props[:summary_below] = summary_below unless summary_below.nil?
      props[:summary_right] = summary_right unless summary_right.nil?
      props[:show_outline_symbols] = show_outline_symbols unless show_outline_symbols.nil?
      props[:apply_styles] = apply_styles unless apply_styles.nil?
      props.merge!(validated)
      DslHelpers.check_option_types(:outline_properties, props)
      @sheet_properties[:outline_properties] = props
      @sheet_properties[:summary_below] = props[:summary_below] unless props[:summary_below].nil?
      @sheet_properties[:summary_right] = props[:summary_right] unless props[:summary_right].nil?
      @settings.called(:outline_properties)
      nil
    end

    # Sets worksheet outline and grouping view properties.
    #
    # @param opts [Hash, Elements::OutlineProperties] Outline properties.
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::OutlineProperties opts) -> void
    def outline_properties=(opts)
      check_open!
      h = DslHelpers.given_options("outline_properties=", opts)
      validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      @settings.merged(:outline_properties, @sheet_properties[:outline_properties], validated)
      outline_properties(**validated)
      @settings.assigned(:outline_properties, opts)
      nil
    end

    # Adds a chart to the worksheet.
    #
    # @example A chart without a legend
    #   s.chart(:line, series: [{ values: "Sheet1!$B$2:$B$5" }], legend: false)
    #
    # @param type [Symbol, nil] Optional chart type (e.g. :column, :bar, :column3d, :line).
    # @param options [Hash] Chart configuration options. A chart has a legend at the right unless `legend:`
    #   says otherwise; `legend: false` leaves it out. The cells of a series without a sheet, such as
    #   "B2:B5", are those of this sheet.
    #   `width_emu:` and `height_emu:` give a size in EMUs in place of `to_column:` and `to_row:`.
    # @yield [builder]
    # @yieldparam builder [Xlsxrb::ChartBuilder]
    # @return [void]
    # @api public
    #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> void
    def chart(type = nil, **options)
      check_open!
      type = Elements::Enums.normalize_input!(:chart_type, type, name: :type) unless type.nil?
      options = options.empty? ? {} : DslHelpers.chart_keywords(options)
      options = options.merge(type: type) if type
      if block_given?
        builder = ChartBuilder.new
        builder.options.update(options.transform_values(&:dup))
        yield builder
        DslHelpers.warn_chart_block(options, builder.options)
        options = DslHelpers.held_chart_drawing(builder.options.merge(options))
      end
      DslHelpers.warn_bar_chart_without_direction(options)
      DslHelpers.warn_chart_line_tokens(options)
      DslHelpers.warn_renamed_values(:chart, options)
      options = DslHelpers.chart_of_sheet(DslHelpers.held_chart_keywords(options), @name)
      DslHelpers.warn_chart_references(options)
      DslHelpers.warn_chart_values(options)
      DslHelpers.warn_unused_chart_keywords(options)
      options = DslHelpers.stacked_chart(options)
      ExcelInput.check_chart(options) if @strict_excel_mode
      options = DslHelpers.place_drawing!(:chart, { from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0 }.merge(options))
      @charts << options
      nil
    end

    # Adds a hyperlink to a cell. A cell has one: a second one replaces it with a deprecation
    # warning, and raises +ArgumentError+ from version 0.4.0.
    #
    # @param cell [String, Integer] Cell coordinate (e.g. "A1").
    # @param url [String, URI::Generic, Elements::Hyperlink, nil] Target external URL, or a link made with {Xlsxrb.hyperlink}
    #   or read from a workbook, which gives its display text, tooltip, and location too.
    # @param display [String, nil] Optional display text.
    # @param tooltip [String, nil] Optional hover tooltip text.
    # @param location [String, nil] Optional internal sheet location (e.g. "Sheet2!A1").
    # @return [void]
    # @api public
    #: (String | Symbol cell, ?(String | Symbol | URI::Generic | Elements::Hyperlink)? url, ?display: String?, ?tooltip: String?, ?location: String?) -> void
    def hyperlink(cell, url = nil, display: nil, tooltip: nil, location: nil)
      check_open!
      cell = DslHelpers.range_ref!(cell, context: "hyperlink")
      link = DslHelpers.hyperlink_entry(cell, url, { display: display, tooltip: tooltip, location: location })
      ExcelInput.check_length("The tooltip of the link on #{cell}", :tooltip, link[:tooltip]) if @strict_excel_mode
      DslHelpers.add_hyperlink(@hyperlinks, @linked_cells, link)
      ExcelInput.check_links(@hyperlinks.size) if @strict_excel_mode
      nil
    end

    # Returns the auto-filter range for the worksheet, or nil if none.
    #
    # @return [String, nil]
    # @api public
    attr_reader :auto_filter #: String?

    # Sets the auto-filter range for the worksheet.
    #
    # @param range [String, Symbol, nil] Cell range (e.g. "A1:E100").
    # @return [String, nil]
    # @api public
    #: ((String | Symbol)? range) -> String?
    def auto_filter=(range)
      check_open!
      @auto_filter = range.nil? ? nil : Elements.frozen_value(DslHelpers.range_ref!(range, context: "auto_filter"))
      if @strict_excel_mode
        @tables.each { |table| ExcelInput.check_filter(table, @auto_filter) }
        ExcelInput.check_sort_state(@sort_state, @auto_filter)
      end
      @auto_filter
    end

    # Configures filtering rules on a specific column of an auto-filter.
    #
    # @param col_id [Integer, String, Symbol] 0-based index of the column in the range of the auto-filter, or a column
    #   letter ("A", :B), which stands for its own index until 0.4.0 and is warned about if the range does not start in column A.
    # @param filter [Hash, Array, Elements::FilterColumn] Filter criteria with their +type:+ (e.g. <tt>{ type: :custom,
    #   operator: :greater_than, value: 5 }</tt>), the values that are shown, or a filter column of another sheet.
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col_id, (Hash[untyped, untyped] | Array[untyped] | Elements::FilterColumn | String | Numeric) filter) -> void
    def filter_column(col_id, filter)
      check_open!
      index = Elements::Cell._column_index(col_id)
      criteria = DslHelpers.filter_criteria(filter)
      ExcelInput.check_filter_column(index, criteria) if @strict_excel_mode
      DslHelpers.hold_filter_letter(@filter_letters, index, col_id)
      @filter_columns[index] = criteria
      nil
    end

    # Configures or queries column sort state for the sheet.
    #
    # When called with no arguments, returns the {Elements::SortState} value object.
    # When called with arguments, updates sort state and returns nil.
    #
    # @param ref [String, Symbol, nil] The sorted range.
    # @param sort_conditions [Array<Hash>, nil] List of sort condition definitions.
    # @param case_sensitive [Boolean] Whether sorting is case sensitive.
    # @param sort_method [Symbol, nil] Sort method (:stroke, :pin_yin, :none).
    # @param opts [Hash] Additional sort state options.
    # @return [Elements::SortState, nil, void]
    # @api public
    #: () -> Elements::SortState?
    #: (?(String | Symbol)? ref, ?Array[Hash[untyped, untyped]]? sort_conditions, ?case_sensitive: bool, ?sort_method: Symbol?, **untyped opts) -> void
    def sort_state(ref = nil, sort_conditions = nil, case_sensitive: false, sort_method: nil, **opts)
      options = DslHelpers.given_sort_state(ref, sort_conditions, { case_sensitive: case_sensitive, sort_method: sort_method, **opts })
      return (Elements::SortState.new(**@sort_state) if @sort_state) if options.nil?

      check_open!
      ExcelInput.check_sort_state(options, @auto_filter) if @strict_excel_mode
      @sort_state = options
      @settings.called(:sort_state)
      nil
    end

    # Sets column sort state for the sheet.
    #
    # @param opts [Elements::SortState, Hash, nil] Sort state options.
    # @return [void]
    # @api public
    #: (Elements::SortState | Hash[Symbol, untyped] | nil opts) -> void
    def sort_state=(opts)
      check_open!
      if opts.nil?
        @sort_state = nil
      else
        h = DslHelpers.given_options("sort_state=", opts)
        validated = DslHelpers.sort_state_keywords(h)
        DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
        @sort_state = DslHelpers.sort_state_options(validated)
        ExcelInput.check_sort_state(@sort_state, @auto_filter) if @strict_excel_mode
      end
      @settings.assigned(:sort_state, opts)
      nil
    end

    # Adds a data validation rule to a cell, range, or coordinates.
    #
    # @param sqref [String, Symbol, nil] Target cell or range reference (e.g. "B2:B100").
    # @param opts [Hash] Validation configuration (e.g. type: :list, formula1: '"Option1,Option2"', or coordinate options `columns:`, `rows:`, `except_rows:`, `list:`).
    #   Excel refuses a value that the rule does not allow; +show_error_message: false+ lets every value in.
    # @yield [data_validation_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?(String | Symbol)? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> void
    def data_validation(sqref = nil, **opts, &)
      check_open!
      normalized_list = DslHelpers.normalize_data_validation(sqref, **opts, &)
      ExcelInput.check_data_validation(normalized_list) if @strict_excel_mode
      @data_validations.concat(normalized_list)
      nil
    end

    # Adds a conditional formatting rule to a cell range.
    # Supports block configuration via {ConditionalFormatBuilder} and coordinate targeting (:columns, :rows).
    #
    # @param sqref [String, Symbol, nil] Target cell range reference (e.g. "C2:C50").
    # @param opts [Hash] Rule options (e.g. type: :cell_is, operator: :greater_than, formulas: "100").
    # @option opts [Symbol] :type The type of the rule. Without it, the rule has the type that its other options tell:
    #   +:color_scale+, +:data_bar+, +:icon_set+, +:time_period+, +:top10+ (+rank:+), +:above_average+, +:contains_text+
    #   (+text:+), +:cell_is+ (+operator:+ and +formulas:+), or +:expression+ (+formulas:+).
    # @option opts [String, Numeric, Date, Time, Array<String, Numeric, Date, Time>] :formulas The formulas or operands of the
    #   rule; one needs no Array.
    # @option opts [String] :text The text of a +:contains_text+, +:not_contains_text+, +:begins_with+, or +:ends_with+ rule.
    #   The formula of the rule is made from it unless +formulas:+ is given. Case is ignored, and +*+ and +?+ in the
    #   text of the first two stand for any characters, as in Excel.
    # @option opts [Hash] :font The font of matching cells (e.g. +{ bold: true, color: "FF0000" }+).
    # @option opts [Hash] :fill The fill of matching cells (e.g. +{ pattern_type: :solid, foreground_color: "FFFF00" }+).
    # @option opts [Hash] :color_scale The color scale of a +:color_scale+ rule (e.g. +{ colors: %w[F8696B 63BE7B] }+).
    # @option opts [Hash] :data_bar The data bar of a +:data_bar+ rule (e.g. +{ color: "5A8DD4" }+).
    # @option opts [Hash] :icon_set The icon set of an +:icon_set+ rule (e.g. +{ icon_style: :three_arrows }+).
    #   Each of the three also takes +thresholds:+ (+cfvo+ in the file), where its colors or icons change: an Array of Hashes of
    #   +type:+ (+:number+, +:percent+, +:percentile+, +:formula+, +:min+, or +:max+), +value:+, and +greater_than_or_equal:+.
    # @option opts [Hash] :dxf The format of matching cells as one Hash. Deprecated where it holds a font, a fill, or both:
    #   0.4.0 takes these as +font:+ and +fill:+. A border, a number format, an alignment, or a protection is given here.
    # @option opts [Integer] :differential_format_id Pre-registered differential format index (dxfId).
    # @yield [conditional_format_builder] Optional block for configuration.
    # @return [void]
    # @api public
    #: (?(String | Symbol)? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> void
    def conditional_format(sqref = nil, **opts, &)
      check_open!
      normalized_list = DslHelpers.conditional_format_rules(sqref, opts, &)
      problem = DslHelpers.rule_format_problem(normalized_list[0])
      raise ArgumentError, problem if problem

      ExcelInput.check_conditional_format(normalized_list) if @strict_excel_mode
      @conditional_formats.concat(normalized_list)
      nil
    end

    # Adds an Excel Table (ListObject) to the sheet.
    #
    # @param ref [String, Symbol, nil] The table range (e.g. "A1:D20").
    # @param columns [Array<String>, nil] Column header names.
    # @param name [String, nil] Table name identifier.
    # @param display_name [String, nil] Table display name.
    # @param style [String, nil] Deprecated; rejected in 0.4.0. Use +style_info:+.
    # @param opts [Hash] Additional table properties.
    # @option opts [String, Hash, Elements::TableStyleInfo, false] :style_info The style of the table: the name of a table style
    #   (e.g. "TableStyleMedium2"), a Hash of the name and the flags of the style, or false for a table without a style
    #   (e.g. +{ name: "TableStyleMedium2", show_row_stripes: false, show_first_column: true }+).
    # @yield [table_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?(String | Symbol)? ref, ?columns: Array[String | Hash[Symbol, untyped]]?, ?name: (String | Symbol)?, ?display_name: (String | Symbol)?, ?style: untyped, **untyped opts) ?{ (TableBuilder) -> void } -> void
    def table(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts)
      check_open!
      DslHelpers.warn_table_style_keywords(style, opts)
      opts = opts.dup
      columns = DslHelpers.rename_table_columns(columns)
      if block_given?
        ref = DslHelpers.second_range(DslHelpers.range_ref!(ref, context: "table"), opts.delete(:ref), "table") { |given| DslHelpers.range_ref!(given, context: "table") } if ref
        builder = TableBuilder.new(ref, columns: columns, name: name, display_name: display_name, style: style, **opts)
        yield builder
        opts = builder.to_h
        # The builder starts with what was given, so that what it holds is what the block leaves.
        ref, columns, name, display_name, style = %i[ref columns name display_name style].map { |key| opts.delete(key) }
      end
      ref ||= opts.delete(:ref)
      raise ArgumentError, "table ref must be provided" unless ref
      raise ArgumentError, "table columns must be provided" if columns.nil?

      tbl = DslHelpers.normalize_table_options(ref, columns: columns, name: name, display_name: display_name, style: style, **opts)
      DslHelpers.warn_renamed_values(:table_columns, columns)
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
      ExcelInput.check_table(tbl, @auto_filter) if @strict_excel_mode
      @tables << tbl
      nil
    end

    # Adds a Pivot Table to the sheet.
    #
    # @param source_ref [String, Symbol] Source data range (e.g. "DataSheet!A1:D100").
    # @param row_fields [Array<Integer, String>] Field names or indices for row headers.
    # @param data_fields [Array<String, Integer, Hash>] Data aggregation fields: field names or indices, or a Hash with +field:+ and the options of each.
    #   +show_data_as:+ takes +:normal+, +:difference+, +:percent+, +:percent_difference+, +:run_total+, +:percent_of_row+,
    #   +:percent_of_column+, +:percent_of_total+, or +:index+.
    # @param column_fields [Array<String, Integer>, nil] Field names or indices for columns.
    # @param ref [String, Symbol, nil] Deprecated; rejected in 0.4.0. Use +destination:+.
    # @param name [String, nil] Pivot table name.
    # @param field_names [Array<String>, nil] The names of the fields, one for each column of the source (default: the texts of its header
    #   cells). They have to be those texts: Excel reads them again when it opens the file, and shows a field with another name empty.
    # @param items [Hash{Integer => Array}, nil] Items of each field, by 0-based field index.
    # @option opts [String] :destination Cell of the top-left corner of the pivot table (default: "E1").
    #   The cells the table takes have to be empty: Excel shows #SPILL! in it otherwise.
    # @option opts [String, Hash, Elements::PivotTableStyleInfo] :style_info The style: its name (e.g. "PivotStyleLight16"), or a Hash of +name:+ and
    #   the flags +show_row_headers:+, +show_column_headers:+, +show_row_stripes:+, +show_column_stripes:+, and +show_last_column:+.
    # @option opts [Hash] :cache The settings of the cache, in which the file keeps the source: +save_data:+, +enable_refresh:+, +refreshed_by:+,
    #   +refreshed_version:+, +created_version:+, +record_count:+, and +optimize_memory:+.
    # @return [void]
    # @api public
    #: (String | Symbol source_ref, row_fields: Array[String | Integer], data_fields: Array[String | Integer | Hash[Symbol, untyped]], ?column_fields: Array[String | Integer]?, ?ref: (String | Symbol)?, ?name: String?, ?field_names: Array[String]?, ?items: Hash[Integer, Array[untyped]]?, **untyped opts) -> void
    def pivot_table(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts)
      check_open!
      entry = DslHelpers.normalize_pivot_table_options(
        source_ref,
        row_fields: row_fields, data_fields: data_fields, column_fields: column_fields,
        ref: ref, name: name, field_names: field_names, items: items, **opts, &method(:pivot_header)
      )
      DslHelpers.warn_renamed_values(:pivot_data_fields, data_fields)
      ExcelInput.check_pivot_table(entry) if @strict_excel_mode
      @pivot_tables ||= []
      @pivot_tables << entry
    end

    # Adds a cell comment / note.
    #
    # @param cell [String, Symbol] Cell reference (e.g. "B2").
    # @param text [String, Elements::RichText, Elements::Comment] The comment text, or rich text made with {Xlsxrb.rich_text}.
    #   A comment made with {Xlsxrb.comment} or read from a workbook gives its author, its visibility, and its box too.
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
    #: (String | Symbol cell, String | Symbol | Numeric | Elements::RichText | Elements::Comment text, ?author: String | Symbol, ?visible: bool, ?from_column: Integer?, ?from_column_offset: Integer?, ?from_row: Integer?, ?from_row_offset: Integer?, ?to_column: Integer?, ?to_column_offset: Integer?, ?to_row: Integer?, ?to_row_offset: Integer?) -> void
    def comment(cell, text, author: "Author", visible: false,
                from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
      check_open!
      cell = DslHelpers.cell_ref!(cell, context: "comment")
      cm = DslHelpers.comment_entry(
        cell, text, { author: author, visible: visible, from_column: from_column, from_column_offset: from_column_offset, from_row: from_row, from_row_offset: from_row_offset,
                      to_column: to_column, to_column_offset: to_column_offset, to_row: to_row, to_row_offset: to_row_offset }
      )
      ExcelInput.check_comment(cm, @commented_cells) if @strict_excel_mode
      @comments << cm
      nil
    end

    # Adds a threaded comment to a cell.
    #
    # @param cell [String, Symbol] Cell reference (e.g. "B2").
    # @param text [String, Elements::ThreadedComment] The comment text, or a comment read from a workbook, which gives its author,
    #   time, ids, and resolved flag too.
    # @param author [String] Author display name.
    # @param created [Time, Date, String, nil] When the comment was created: a Time, a Date, or an ISO 8601 String that is
    #   written as it is. Without it, the time of the call.
    # @param created_at [String, Time, nil] Deprecated; rejected in 0.4.0. Use +created:+.
    # @param id [String, nil] GUID of this comment, such as SecureRandom.uuid returns. Without it, a new one.
    # @param parent_id [String, nil] GUID of the comment before this one that starts the thread, for a reply.
    # @param resolved [Boolean, nil] Optional resolved flag.
    # @param author_id [String, nil] Optional author/user ID.
    # @param provider_id [String, nil] Optional provider ID.
    # @return [void]
    # @api public
    #: (String | Symbol cell, String | Symbol | Numeric | Elements::ThreadedComment text, ?author: untyped, ?created: untyped, ?created_at: untyped, ?id: String?, ?parent_id: String?, ?resolved: bool?, ?author_id: String?, ?provider_id: String?) -> void
    def threaded_comment(cell, text, author: "Author", created: nil, created_at: nil, id: nil, parent_id: nil, resolved: false, author_id: nil, provider_id: nil)
      check_open!
      ref_str = DslHelpers.cell_ref!(cell, context: "threaded_comment")
      entry = DslHelpers.threaded_comment_entry(
        ref_str, text, { author: author, created: DslHelpers.threaded_comment_created(created, created_at), id: id, parent_id: parent_id, resolved: resolved,
                         author_id: author_id, provider_id: provider_id }
      )
      ExcelInput.check_threaded_comment(entry, @threads, @commented_cells) if @strict_excel_mode
      @threaded_comments << entry
      nil
    end

    # Adds a sparkline group to the sheet.
    #
    # @param sparklines [Array<Hash>] List of { formula:, sqref: } items. A data range
    #   without a sheet, such as "A1:E1", is that of this sheet.
    # @param type [Symbol, nil] :line (default), :column, or :stacked.
    # @param opts [Hash] Color and formatting options, by the names of the attributes of {Elements::SparklineGroup}.
    #   +manual_min:+ and +manual_max:+ set the type of their axis to :custom, and +color_axis:+ shows the axis.
    # @return [void]
    # @api public
    #: (sparklines: Array[String | Hash[Symbol, untyped] | Elements::Sparkline], ?type: Symbol?, **untyped opts) -> void
    def sparkline_group(sparklines:, type: nil, **opts)
      check_open!
      validated = DslHelpers.normalize_sparkline_colors!(
        DslHelpers.validate_enum_fields!(
          DslHelpers.sparkline_group_keywords(opts),
          DslHelpers::SPARKLINE_GROUP_ENUMS
        )
      )
      sparklines = DslHelpers.sparklines_of_sheet(DslHelpers.sparkline_entries(sparklines), @name)
      DslHelpers.warn_sparklines_without_data(sparklines)
      ExcelInput.check_sparklines(sparklines) if @strict_excel_mode
      group = { sparklines: sparklines }
      group[:type] = Elements::Enums.normalize_input!(:sparkline_type, type || :line, name: :type)
      group.merge!(validated)
      @sparkline_groups << group
      nil
    end

    # Merges a range of cells into a single cell.
    #
    # @example Merge with string range
    #   sheet.merge("A1:C1")
    #
    # @param range [String, Symbol] Cell range (e.g. "A1:B2").
    # @return [void]
    # @api public
    #: (String | Symbol range) -> void
    def merge(range)
      check_open!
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
    # @param top_left_cell [String, Symbol, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [Symbol, nil] Active pane identifier (:bottom_right, :top_right, :bottom_left, :top_left).
    # @return [Elements::FreezePane, nil, void]
    # @api public
    #: () -> Elements::FreezePane?
    #: (?row: Integer | nil, ?column: (Integer | String)?, ?top_left_cell: (String | Symbol)?, ?active_pane: Symbol?) -> void
    def freeze_pane(row: nil, column: nil, top_left_cell: nil, active_pane: nil)
      if row.nil? && column.nil? && top_left_cell.nil? && active_pane.nil?
        return @freeze_pane ? Elements::FreezePane.new(**@freeze_pane) : nil
      end

      check_open!

      @freeze_pane = DslHelpers.freeze_pane_attributes(row: row, column: column, top_left_cell: top_left_cell, active_pane: active_pane)
      ExcelInput.check_freeze_pane(@freeze_pane) if @strict_excel_mode
      DslHelpers.warn_two_panes(@freeze_pane, @split_pane)
      @settings.called(:freeze_pane)
      nil
    end

    # Sets or clears freeze pane configuration.
    #
    # @param opts [Elements::FreezePane, Hash, nil] Freeze pane options.
    # @return [void]
    # @api public
    #: (Elements::FreezePane | Hash[Symbol | String, untyped] | nil opts) -> void
    def freeze_pane=(opts)
      check_open!
      if opts.nil?
        @freeze_pane = nil
      else
        attributes = opts.is_a?(Hash) && opts.key?(:col) ? { column: opts[:col] }.merge(opts.except(:col)) : opts
        attributes = DslHelpers.setting_attributes(Elements::FreezePane, attributes, "freeze_pane=")
        @freeze_pane = DslHelpers.freeze_pane_attributes(**attributes.except(:state))
        ExcelInput.check_freeze_pane(@freeze_pane) if @strict_excel_mode
      end
      DslHelpers.warn_two_panes(@freeze_pane, @split_pane)
      @settings.assigned(:freeze_pane, opts)
      nil
    end

    # Splits window panes without freezing or queries split pane settings (<pane>).
    #
    # When called with no arguments, returns the {Elements::SplitPane} value object or nil.
    # When called with arguments, configures the split pane and returns nil.
    #
    # @param x_split [Integer, nil] Distance of the split from the left edge, in twentieths of a point
    #   (2000 is 100 points). In 0.4.0 it is in points.
    # @param y_split [Integer, nil] Distance of the split from the top edge, in the same unit.
    # @param top_left_cell [String, Symbol, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [Symbol, nil] Active pane identifier (:bottom_right, :top_right, :bottom_left, :top_left).
    # @return [Elements::SplitPane, nil, void]
    # @api public
    #: () -> Elements::SplitPane?
    #: (?x_split: Numeric?, ?y_split: Numeric?, ?top_left_cell: (String | Symbol)?, ?active_pane: Symbol?) -> void
    def split_pane(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil)
      if x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
        return @split_pane ? Elements::SplitPane.new(**@split_pane) : nil
      end

      check_open!

      @split_pane = DslHelpers.split_pane_attributes(x_split: x_split, y_split: y_split, top_left_cell: top_left_cell, active_pane: active_pane)
      DslHelpers.warn_two_panes(@freeze_pane, @split_pane)
      @settings.called(:split_pane)
      nil
    end

    # Sets or clears split pane configuration.
    #
    # @param opts [Elements::SplitPane, Hash, nil] Split pane options.
    # @return [void]
    # @api public
    #: (Elements::SplitPane | Hash[Symbol | String, untyped] | nil opts) -> void
    def split_pane=(opts)
      check_open!
      @split_pane = if opts.nil?
                      nil
                    else
                      DslHelpers.split_pane_attributes(**DslHelpers.setting_attributes(Elements::SplitPane, opts, "split_pane="))
                    end
      DslHelpers.warn_two_panes(@freeze_pane, @split_pane)
      @settings.assigned(:split_pane, opts)
      nil
    end

    # Adds the active cell and the selected ranges of a pane (<selection>).
    #
    # A frozen or split sheet has a selection for each of its panes. A call for another +pane+ adds
    # its selection, and one for the same pane replaces it.
    #
    # When called with no arguments, returns the selection ({Elements::Selection}, Array, or nil).
    # That is deprecated and removed in 0.4.0; use {#selections}.
    #
    # @param active_cell [String, Symbol, nil] Active cell reference (e.g. "A1") or range (e.g. "A1:D10").
    # @param sqref [String, Symbol, nil] Selected range reference (e.g. "A1:D10").
    # @param pane [Symbol, nil] Target pane (:top_left, :top_right, :bottom_left, :bottom_right).
    # @return [Elements::Selection, Array<Elements::Selection>, nil, void]
    # @api public
    #: () -> (Elements::Selection | Array[Elements::Selection])?
    #: (?(String | Symbol)? active_cell, ?sqref: (String | Symbol)?, ?pane: Symbol?) -> void
    def selection(active_cell = nil, sqref: nil, pane: nil)
      if active_cell.nil? && sqref.nil? && pane.nil?
        Deprecation.warn("Reading selection of a sheet is deprecated and will be removed in 0.4.0; use selections, which is always an Array.")
        return nil if @selection.nil?
        return @selection.map { |s| Elements::Selection.new(**s) } if @selection.is_a?(Array)

        return Elements::Selection.new(**@selection)
      end

      check_open!

      active_cell, sqref = DslHelpers.selection_refs(active_cell, sqref)
      sel = { active_cell: active_cell, sqref: sqref }
      sel[:pane] = Elements::Enums.normalize_input!(:pane, pane, name: :pane) if pane
      @selection = DslHelpers.with_selection(@selection, sel)
      nil
    end

    # Returns the selection of each pane defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::Selection>] A frozen copy; {#selection} adds to the sheet.
    # @api public
    #: () -> Array[Elements::Selection]
    def selections
      held_as(:selections, [@selection].flatten.compact)
    end

    # Sets or clears the selection configuration.
    #
    # @param opts [Elements::Selection, Array<Elements::Selection, Hash>, Hash, nil]
    # @return [void]
    # @api public
    #: (Elements::Selection | Array[Elements::Selection | Hash[Symbol | String, untyped]] | Hash[Symbol | String, untyped] | nil opts) -> void
    def selection=(opts)
      check_open!
      @selection = case opts
                   when nil then nil
                   when Array then opts.map { |spec| DslHelpers.selection_attributes(spec) }
                   else DslHelpers.selection_attributes(opts)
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

      check_open!

      @page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(
        DslHelpers.normalize_page_margins(
          left: left, right: right, top: top, bottom: bottom, header: header, footer: footer
        )
      )
      @settings.called(:page_margins)
      nil
    end

    # Sets or clears page margins configuration.
    #
    # @param opts [Hash, Elements::PageMargins, nil]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageMargins | nil opts) -> void
    def page_margins=(opts)
      check_open!
      if opts.nil?
        @page_margins = nil
      else
        h = DslHelpers.given_options("page_margins=", opts)
        @page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(DslHelpers.normalize_page_margins(**h))
      end
      @settings.assigned(:page_margins, opts)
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

      check_open!
      validated = DslHelpers.page_setup_attributes(opts)
      @page_setup.merge!(validated)
      ExcelInput.check_page_setup(validated) if @strict_excel_mode
      @sheet_properties[:fit_to_page] = true if (validated.key?(:fit_to_width) || validated.key?(:fit_to_height)) && !@sheet_properties.key?(:fit_to_page)
      @settings.called(:page_setup)
      nil
    end

    # Sets page setup configuration.
    #
    # @param opts [Hash, Elements::PageSetup]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageSetup | nil opts) -> void
    def page_setup=(opts)
      check_open!
      @page_setup = DslHelpers.page_setup_attributes(opts)
      ExcelInput.check_page_setup(@page_setup) if @strict_excel_mode
      @sheet_properties[:fit_to_page] = true if (@page_setup[:fit_to_width] || @page_setup[:fit_to_height]) && !@sheet_properties.key?(:fit_to_page)
      @settings.assigned(:page_setup, opts)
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
      check_open!
      DslHelpers.warn_flag("fit_to_page=", enabled) unless enabled.nil?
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
    # Excel shows +first_header:+ and +first_footer:+ with +different_first: true+, and +even_header:+ and
    # +even_footer:+ with +different_odd_even: true+.
    #
    # @param opts [Hash] Header and footer options (e.g. odd_header: "&CHeader Text").
    # @return [Elements::HeaderFooter, void]
    # @api public
    #: () -> Elements::HeaderFooter
    #: (**untyped opts) -> void
    def header_footer(**opts)
      return Elements::HeaderFooter.new(**@header_footer) if opts.empty?

      check_open!
      @header_footer.merge!(DslHelpers.validate_renamed_keywords(Elements::HeaderFooter, opts, "header_footer"))
      ExcelInput.check_header_footer(opts) if @strict_excel_mode
      DslHelpers.warn_unshown_header_footer(@header_footer, opts)
      @settings.called(:header_footer)
      nil
    end

    # Sets header and footer configuration.
    #
    # @param opts [Hash, Elements::HeaderFooter]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::HeaderFooter | nil opts) -> void
    def header_footer=(opts)
      check_open!
      opts = DslHelpers.given_options("header_footer=", opts) unless opts.is_a?(Elements::HeaderFooter)
      @header_footer = DslHelpers.validate_renamed_keywords(Elements::HeaderFooter, opts, "header_footer=")
      ExcelInput.check_header_footer(@header_footer) if @strict_excel_mode
      DslHelpers.warn_unshown_header_footer(@header_footer, opts)
      @settings.assigned(:header_footer, opts)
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

      check_open!
      @print_options.merge!(DslHelpers.validate_strict_keywords(Elements::PrintOptions, opts))
      @settings.called(:print_options)
      nil
    end

    # Replaces print options with the given hash or {Elements::PrintOptions} object.
    #
    # @param opts [Hash, Elements::PrintOptions]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PrintOptions | nil opts) -> void
    def print_options=(opts)
      check_open!
      h = DslHelpers.given_options("print_options=", opts)
      @print_options = DslHelpers.validate_strict_keywords(Elements::PrintOptions, h)
      @settings.assigned(:print_options, opts)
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
    # @param range [String, Symbol, nil] Cell range reference (e.g. "A1:A10").
    # @param sheet [String, nil] Reference sheet name (defaults to current sheet).
    # @param scope [String, Symbol, nil] Scope identifier (:workbook or sheet name).
    # @param comment [String, nil] Comment that Excel shows for the name in its Name Manager.
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?sheet: String?, ?scope: (String | Symbol)?, ?comment: String?) -> void
    def defined_name(name, value = nil, hidden: false, columns: nil, rows: nil, range: nil, sheet: nil, scope: nil, comment: nil)
      check_open!
      local_sheet = DslHelpers.resolve_defined_name_scope(scope, current_sheet: @name)
      name = Ooxml::Utils.utf8_text(name.to_s) if name.is_a?(String) || name.is_a?(Symbol)
      if @strict_excel_mode
        DslHelpers.validate_defined_name!(name)
        key = DslHelpers.defined_name_key!(name, local_sheet, @defined_name_keys)
      end
      DslHelpers.check_option_types(:defined_name, { hidden: hidden, sheet: sheet, comment: comment })
      normalized_val = DslHelpers.normalize_defined_name_value(value, sheet: sheet, columns: columns, rows: rows, range: range, default_sheet: @name)
      ExcelInput.check_formulas("the defined name #{name}", normalized_val, :name) if @strict_excel_mode
      ExcelInput.check_length("The comment of the defined name #{name}", :name_comment, comment) if @strict_excel_mode
      entry = { name: name, value: normalized_val, hidden: hidden }
      entry[:local_sheet_name] = local_sheet if local_sheet
      entry[:comment] = Ooxml::Utils.utf8_text(comment.to_s) if comment
      @defined_names << entry
      @defined_name_keys[key] = true if key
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
    # @param range [String, Symbol, nil] Cell range (e.g. "A1:H50").
    # @return [String, nil]
    # @api public
    #: ((String | Symbol)? range) -> String?
    def print_area=(range)
      check_open!
      range = DslHelpers.print_area!(range) unless range.nil?
      @print_area = Elements.frozen_value(range)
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
      return @print_titles ? Elements::PrintTitles.new(**@print_titles.to_h) : nil if rows.nil? && columns.nil?

      check_open!
      norm_rows = rows.nil? ? @print_titles&.rows : DslHelpers.normalize_print_titles_rows(rows)
      norm_cols = columns.nil? ? @print_titles&.columns : DslHelpers.normalize_print_titles_columns(columns)
      ExcelInput.check_print_titles(norm_rows, norm_cols)
      @print_titles = Elements::PrintTitles.new(rows: norm_rows, columns: norm_cols)
      @settings.called(:print_titles)
      nil
    end

    # Sets repeating print titles for the worksheet.
    #
    # @param opts [Elements::PrintTitles, Hash, nil] Options with :rows and/or :columns.
    # @return [Elements::PrintTitles, Hash, nil]
    # @api public
    #: (Elements::PrintTitles | Hash[Symbol, untyped] | nil opts) -> (Elements::PrintTitles | Hash[Symbol, untyped] | nil)
    def print_titles=(opts)
      check_open!
      if opts.nil?
        @print_titles = nil
      else
        h = DslHelpers.given_options("print_titles=", opts)
        @settings.merged(:print_titles, @print_titles.to_h, h)
        print_titles(**h)
      end
      @settings.assigned(:print_titles, opts)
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
        check_open!
        @sheet_protection = DslHelpers.normalize_protection_options(opts, element_class: Elements::SheetProtection)
        @settings.called(:sheet_protection)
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
      check_open!
      if opts.nil? || opts == false
        @sheet_protection = nil
      elsif opts == true
        @sheet_protection = DslHelpers.normalize_protection_options({ sheet: true }, element_class: Elements::SheetProtection)
      else
        h = DslHelpers.given_options("sheet_protection=", opts)
        @sheet_protection = DslHelpers.normalize_protection_options(h, element_class: Elements::SheetProtection)
      end
      @settings.assigned(:sheet_protection, opts)
      nil
    end

    # Inserts an embedded image from raw binary data.
    #
    # @param file_data [String] Binary image data.
    # @param extension [String, Symbol, nil] Optional expected image extension; auto-detected from bytes when nil.
    # @param from_column [Integer, nil] Top-left starting column (0-based); the first one if not given.
    # @param from_row [Integer, nil] Top-left starting row (0-based); the first one if not given.
    # @param to_column [Integer, nil] Bottom-right ending column (0-based). If not given, 5, or 5 columns after
    #   +from_column+ from there on.
    # @param to_row [Integer, nil] Bottom-right ending row (0-based). If not given, 10, or 10 rows after +from_row+
    #   from there on.
    # @param opts [Hash] Additional image anchoring options.
    # @option opts [Integer] :width_emu Width in EMUs (English Metric Units), together with +height_emu:+. An image
    #   with a size and without +to_column:+ and +to_row:+ is drawn in that size; Excel ignores the size of any other.
    # @option opts [Integer] :height_emu Height in EMUs.
    # @option opts [Hash, Elements::DrawingLine] :line Border line: `{ color:, width: }`, the width in points.
    # @option opts [Hash, Elements::SourceRect] :source_rect Part of the image that is shown: how much of each
    #   side is cropped, in percent (`{ top:, bottom:, left:, right: }`, -100 to 100).
    # @option opts [Integer, Float] :alpha_modulation Opacity in percent, 0 to 100.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO file_data, ?extension: (String | Symbol)?, ?from_column: ::Integer?, ?from_row: ::Integer?, ?to_column: ::Integer?, ?to_row: ::Integer?, **untyped opts) -> void
    def image(file_data, extension: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts)
      check_open!
      bytes = DslHelpers.read_image_bytes(file_data, context: "image")
      final_ext, _mime = DslHelpers.normalize_image_format(bytes, extension: extension, context: "image")
      opts = opts.empty? ? {} : DslHelpers.image_keywords(opts)
      img = {
        file_data: bytes, extension: final_ext, name: "",
        from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0,
        edit_as: :one_cell
      }
      img = DslHelpers.place_drawing!(:image, img.merge(opts))
      # The image is the first argument, whose bytes and format are checked above.
      DslHelpers.warn_second_argument(:file_data, bytes, opts[:file_data], "image")
      img[:file_data] = bytes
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
      check_open!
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
        DslHelpers.warn_deprecated_keyword(:file_data, :data, "background_image") if data.key?(:file_data)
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
    # @param width [Numeric, nil] The width in points. With one of the sizes the other keeps the proportions of
    #   the image, and without both the image fits into 72 by 36 points.
    # @param height [Numeric, nil] The height in points.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO data, ?position: Symbol, ?extension: (String | Symbol)?, ?width: Numeric?, ?height: Numeric?) -> void
    def header_footer_image(data, position: :left_header, extension: nil, width: nil, height: nil)
      check_open!
      @header_footer_images << DslHelpers.normalize_header_footer_image(data, position: position, extension: extension, width: width, height: height)
      nil
    end

    # Inserts a drawing shape (e.g. rectangle, callout, arrow).
    #
    # @example A box with a filled background and a bold text
    #   sheet.shape(preset: :round_rect, text: "Total", from_column: 1, to_column: 4,
    #               fill: { color: { scheme: :accent1 } }, line: { color: "000000", width: 1.5 },
    #               font: { bold: true, size: 14 }, paragraph: { alignment: :center }, text_body: { anchor: :center })
    #
    # @param preset [Symbol] Shape preset name (e.g. :rect, :round_rect).
    # @param text [String, nil] Shape label text.
    # @param from_column [Integer, nil] Top-left column; the first one if not given.
    # @param from_row [Integer, nil] Top-left row; the first one if not given.
    # @param to_column [Integer, nil] Bottom-right column. If not given, 5, or 5 columns after +from_column+ from there on.
    # @param to_row [Integer, nil] Bottom-right row. If not given, 5, or 5 rows after +from_row+ from there on.
    # @param opts [Hash] The other keywords of the shape. +fill:+, +line:+, +effects:+, +font:+,
    #   +paragraph:+, +text_body:+, and +end_paragraph_font:+ each take a Hash with lengths in
    #   points, angles in degrees, and opacities and scales in percent; +paragraphs:+ takes one
    #   Hash for each paragraph in place of +text:+. +width_emu:+ and +height_emu:+ give a size in
    #   EMUs in place of +to_column:+ and +to_row:+.
    # @return [void]
    # @api public
    #: (?preset: Symbol, ?text: (String | Symbol | Numeric)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, **untyped opts) -> void
    def shape(preset: :rect, text: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts)
      check_open!
      opts = opts.empty? ? {} : DslHelpers.shape_keywords(opts)
      preset = DslHelpers.shape_preset(preset, opts[:custom_geometry])
      shape_data = {
        preset: preset, text: text,
        from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0
      }
      shape_data[:name] = opts.delete(:name) || "Shape #{@shapes.size + 1}"
      shape_data = DslHelpers.place_drawing!(:shape, shape_data.merge(opts))
      DslHelpers.validate_shape_parts!(shape_data)
      DslHelpers.validate_shape_line_options!(shape_data)
      @shapes << DslHelpers.held_shape(shape_data, "shape")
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
      check_open!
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
      check_open!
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

      check_open!
      validated = DslHelpers.normalize_sheet_properties_options(opts)
      @sheet_properties.merge!(validated)
      @sheet_properties[:page_setup_properties] = (@sheet_properties[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      @settings.called(:sheet_properties)
      nil
    end

    # Replaces worksheet properties with the given hash or {Elements::SheetProperties} object.
    #
    # @param opts [Hash, Elements::SheetProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetProperties | nil opts) -> void
    def sheet_properties=(opts)
      check_open!
      h = DslHelpers.given_options("sheet_properties=", opts)
      validated = DslHelpers.normalize_sheet_properties_options(h)
      validated[:page_setup_properties] = (validated[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      @sheet_properties = validated
      @settings.assigned(:sheet_properties, opts)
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

      check_open!
      @sheet_view.merge!(DslHelpers.sheet_view_attributes(opts))
      @settings.called(:sheet_view)
      nil
    end

    # Replaces sheet view properties with the given hash or {Elements::SheetView} object.
    #
    # @param opts [Hash, Elements::SheetView]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetView | nil opts) -> void
    def sheet_view=(opts)
      check_open!
      h = DslHelpers.given_options("sheet_view=", opts)
      @sheet_view = DslHelpers.sheet_view_attributes(h)
      @settings.assigned(:sheet_view, opts)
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

      check_open!
      @sheet_format = DslHelpers.sheet_format_attributes(@sheet_format, opts)
      @settings.called(:sheet_format)
      nil
    end

    # Replaces sheet format properties with the given hash or {Elements::SheetFormat} object.
    #
    # @param opts [Hash, Elements::SheetFormat]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetFormat | nil opts) -> void
    def sheet_format=(opts)
      check_open!
      @sheet_format = DslHelpers.sheet_format_attributes({}, opts)
      @settings.assigned(:sheet_format, opts)
      nil
    end

    # Inserts a horizontal page break after the specified 0-based row.
    #
    # @param row_index [Integer] 0-based row index.
    # @return [void]
    # @api public
    #: (Integer row_index) -> void
    def row_break(row_index)
      check_open!
      DslHelpers.warn_break_outside(:row_break, row_index, MAX_ROW)
      @row_breaks << { id: row_index, max: 16_383, manual: true }
      ExcelInput.check_breaks("row", @row_breaks.size) if @strict_excel_mode
      nil
    end

    # Inserts a vertical page break after the specified column.
    #
    # @param col [Integer, String, Symbol] Column index (0-based) or letter ("B", :B).
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col) -> void
    def column_break(col)
      check_open!
      col_index = Elements::Cell._column_index(col)
      DslHelpers.warn_break_outside(:column_break, col_index, MAX_COLUMN)
      @col_breaks << { id: col_index, max: 1_048_575, manual: true }
      ExcelInput.check_breaks("column", @col_breaks.size) if @strict_excel_mode
      nil
    end

    # Adds a protected range to the worksheet.
    #
    # @param name [String] Name of the protected range.
    # @param sqref [String, Symbol] Cell range (e.g. "A1:B10").
    # @param password [String, nil] Optional password or hash.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (String name, String | Symbol sqref, ?password: String?, **untyped opts) -> void
    def protected_range(name, sqref, password: nil, **opts)
      check_open!
      sqref = DslHelpers.second_range(DslHelpers.sqref!(sqref, context: "protected_range"), opts[:sqref], "protected_range") do |given|
        DslHelpers.sqref!(given, context: "protected_range")
      end
      name = DslHelpers.given_name("the name of a protected range", name)
      entry = { name: name, sqref: sqref }
      entry[:password] = password if password
      entry.merge!(opts.except(:sqref))
      held = DslHelpers.normalize_protection_options(entry, element_class: Elements::ProtectedRange)
      ExcelInput.check_protected_range(name, @protected_names) if @strict_excel_mode
      @protected_ranges << held
      nil
    end

    # Adds a cell watch to the worksheet.
    #
    # @param ref [String, Symbol] Cell reference (e.g. "A1").
    # @return [void]
    # @api public
    #: (String | Symbol ref) -> void
    def cell_watch(ref)
      check_open!
      @cell_watches << DslHelpers.cell_ref!(ref, context: "cell_watch")
      nil
    end

    # Adds an ignored error entry for the worksheet.
    #
    # @param sqref [String, Symbol] Cell range reference (e.g. "A1" or "A1:B10").
    # @param opts [Hash] Error check flags to ignore (e.g. number_stored_as_text: true, evaluation_error: true).
    # @return [void]
    # @api public
    #: (String | Symbol sqref, ?evaluation_error: bool, ?eval_error: bool, ?two_digit_text_year: bool, ?number_stored_as_text: bool, ?formula: bool, ?formula_range: bool, ?unlocked_formula: bool, ?empty_cell_reference: bool, ?list_data_validation: bool, ?calculated_column: bool) -> void
    def ignored_error(sqref, **opts)
      check_open!
      sqref = DslHelpers.sqref!(sqref, context: "ignored_error")
      @ignored_errors << DslHelpers.check_option_types(:ignored_error, DslHelpers.validate_renamed_keywords(Elements::IgnoredError, opts.merge(sqref: sqref), "ignored_error"))
      DslHelpers.warn_no_ignored_error(sqref, opts)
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

    # Returns the merged cell ranges defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<String>] A frozen copy; {#merge} adds to the sheet.
    # @api public
    #: () -> Array[String]
    def merged_cells
      held_as(:merged_cells, @merge_cells_ranges)
    end

    # Returns the hyperlinks, by the uppercase reference of their cell defined for this worksheet so far, as the built worksheet holds them.
    # In 0.4.0 this is an Array of the hyperlinks, each with its {Elements::Hyperlink#ref}; {#hyperlinks_by_ref} is the Hash.
    #
    # @return [Hash{String => Elements::Hyperlink}] A frozen copy; {#hyperlink} adds to the sheet.
    # @api public
    #: () -> Hash[String, Elements::Hyperlink]
    def hyperlinks
      held_as(:hyperlinks, DslHelpers.hyperlinks_by_ref(@hyperlinks))
    end

    # Returns the hyperlinks defined for this worksheet so far by the uppercase reference of their cell,
    # as the built worksheet holds them.
    #
    # @return [Hash{String => Elements::Hyperlink}] A frozen copy; {#hyperlink} adds to the sheet.
    # @api public
    #: () -> Hash[String, Elements::Hyperlink]
    def hyperlinks_by_ref
      held_as(:hyperlinks, DslHelpers.hyperlinks_by_ref(@hyperlinks))
    end

    # Returns the tables defined for this worksheet so far, as the built worksheet holds them.
    # The workbook gives a table its id, its display name, and the range of its filter when it is built,
    # so they are not set here.
    #
    # @return [Array<Elements::Table>] A frozen copy; {#table} adds to the sheet.
    # @api public
    #: () -> Array[Elements::Table]
    def tables
      held_as(:tables, @tables.map { |table| table_with_style_flags(table) })
    end

    # Returns the data validation rules defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::DataValidation>] A frozen copy; {#data_validation} adds to the sheet.
    # @api public
    #: () -> Array[Elements::DataValidation]
    def data_validations
      held_as(:data_validations, @data_validations)
    end

    # Returns the conditional format rules defined for this worksheet so far, as the built worksheet holds them.
    # The workbook gives a rule its priority and the index of its format when it is built, so they are not
    # set here, and the font and fill options given with a rule are held as they were given.
    #
    # @return [Array<Elements::ConditionalFormat>] A frozen copy; {#conditional_format} adds to the sheet.
    # @api public
    #: () -> Array[Elements::ConditionalFormat]
    def conditional_formats
      held_as(:conditional_formats, @conditional_formats)
    end

    # Returns the comments defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::Comment>] A frozen copy; {#comment} adds to the sheet.
    # @api public
    #: () -> Array[Elements::Comment]
    def comments
      held_as(:comments, @comments)
    end

    # Returns the threaded comments defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::ThreadedComment>] A frozen copy; {#threaded_comment} adds to the sheet.
    # @api public
    #: () -> Array[Elements::ThreadedComment]
    def threaded_comments
      held_as(:threaded_comments, @threaded_comments)
    end

    # Returns the sparkline groups defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::SparklineGroup>] A frozen copy; {#sparkline_group} adds to the sheet.
    # @api public
    #: () -> Array[Elements::SparklineGroup]
    def sparkline_groups
      held_as(:sparkline_groups, @sparkline_groups)
    end

    # Returns the pivot tables defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::PivotTable>] A frozen copy; {#pivot_table} adds to the sheet.
    # @api public
    #: () -> Array[Elements::PivotTable]
    def pivot_tables
      held_as(:pivot_tables, @pivot_tables)
    end

    # Returns the row page breaks defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::PageBreak>] A frozen copy; {#row_break} adds to the sheet.
    # @api public
    #: () -> Array[Elements::PageBreak]
    def row_breaks
      held_as(:row_breaks, @row_breaks)
    end

    # Returns the column page breaks defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::PageBreak>] A frozen copy; {#column_break} adds to the sheet.
    # @api public
    #: () -> Array[Elements::PageBreak]
    def column_breaks
      held_as(:column_breaks, @col_breaks)
    end

    # Returns the protected ranges defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<Elements::ProtectedRange>] A frozen copy; {#protected_range} adds to the sheet.
    # @api public
    #: () -> Array[Elements::ProtectedRange]
    def protected_ranges
      held_as(:protected_ranges, @protected_ranges)
    end

    # Returns the watched cells defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Array<String>] A frozen copy; {#cell_watch} adds to the sheet.
    # @api public
    #: () -> Array[String]
    def cell_watches
      held_as(:cell_watches, @cell_watches)
    end

    # Returns the filter criteria of the auto filter, by 0-based column index defined for this worksheet so far, as the built worksheet holds them.
    #
    # @return [Hash{Integer => Elements::FilterColumn}] A frozen copy; {#filter_column} adds to the sheet.
    # @api public
    #: () -> Hash[Integer, Elements::FilterColumn]
    def filter_columns
      held_as(:filter_columns, @filter_columns)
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
    # @param spec [Elements::PhoneticProperties, Hash, Integer, nil] Options hash or font ID integer.
    # @return [Elements::PhoneticProperties, Hash[Symbol, untyped], Integer, nil]
    # @api public
    #: (Elements::PhoneticProperties | Hash[Symbol | String, untyped] | Integer | nil spec) -> (Elements::PhoneticProperties | Hash[Symbol | String, untyped] | Integer | nil)
    def phonetic_properties=(spec)
      check_open!
      @phonetic_properties = if spec.nil?
                               nil
                             else
                               WorksheetBuilder.normalize_phonetic_properties(spec)
                             end
      spec
    end

    # Normalizes phonetic properties to OOXML schema values.
    #
    # @param spec [Elements::PhoneticProperties, Hash, Integer] The properties, or the index of the font alone.
    # @return [Hash[Symbol, untyped], nil]
    # @raise [ArgumentError] If +spec+ is of another type or has an unknown key.
    # @api private
    #: (untyped spec) -> Hash[Symbol, untyped]?
    def self.normalize_phonetic_properties(spec)
      return { font_id: spec } if spec.is_a?(Integer)

      # The name of the attribute in the file is taken for the index of the font too.
      props = if spec.is_a?(Hash)
                spec.transform_keys { |key| key.to_s == "fontId" ? :font_id : key }
              else
                spec
              end
      props = DslHelpers.setting_attributes(Elements::PhoneticProperties, props, "phonetic_properties=")
      return nil if props.empty?

      {
        font_id: props[:font_id].to_i,
        type: Elements::Enums.normalize_input!(:phonetic_type, props[:type], name: :type),
        alignment: Elements::Enums.normalize_input!(:phonetic_alignment, props[:alignment], name: :alignment)
      }.compact
    end

    # Gets the internal code name of the worksheet.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      Elements.frozen_value(@sheet_properties[:code_name])
    end

    # Sets the internal code name of the worksheet.
    #
    # @param val [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil val) -> String?
    def code_name=(val)
      check_open!
      ExcelInput.check_length("The code_name of a sheet", :code_name, val) if @strict_excel_mode
      DslHelpers.check_option_types(:sheet, { code_name: val })
      @sheet_properties[:code_name] = val&.to_s
    end

    # Configures or queries worksheet calculation properties (<sheetCalcPr>).
    #
    # When called with no arguments, returns the {Elements::SheetCalculationProperties} value object or nil.
    # When called with keyword options, updates calculation properties and returns nil.
    #
    # @param opts [Hash] Calculation properties options (e.g. `full_calculation_on_load: true`).
    # @return [Elements::SheetCalculationProperties, nil, void]
    # @api public
    #: () -> Elements::SheetCalculationProperties?
    #: (**untyped opts) -> void
    def sheet_calculation_properties(**opts)
      return @sheet_calc_pr && Elements::SheetCalculationProperties.new(**@sheet_calc_pr) if opts.empty?

      check_open!
      validated = DslHelpers.validate_renamed_keywords(Elements::SheetCalculationProperties, opts, "sheet_calculation_properties")
      @sheet_calc_pr = (@sheet_calc_pr || {}).merge(validated)
      @settings.called(:sheet_calculation_properties)
      nil
    end

    # Sets worksheet calculation properties (<sheetCalcPr>).
    #
    # @param spec [Hash, Elements::SheetCalculationProperties, nil] Calculation properties hash or value object.
    # @return [Hash, Elements::SheetCalculationProperties, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::SheetCalculationProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalculationProperties | nil)
    def sheet_calculation_properties=(spec)
      check_open!
      @sheet_calc_pr = (DslHelpers.validate_renamed_keywords(Elements::SheetCalculationProperties, spec, "sheet_calculation_properties=") unless spec.nil?)
      @settings.assigned(:sheet_calculation_properties, spec)
      spec
    end

    # Configures or queries worksheet calculation properties (<sheetCalcPr>).
    #
    # @param opts [Hash] Calculation properties options.
    # @return [Elements::SheetCalculationProperties, nil, void]
    # @deprecated Removed in 0.4.0. Use {#sheet_calculation_properties}.
    # @api public
    #: () -> Elements::SheetCalculationProperties?
    #: (**untyped opts) -> void
    def sheet_calc_properties(**opts)
      Deprecation.warn("WorksheetBuilder#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.")
      sheet_calculation_properties(**opts)
    end

    # Sets worksheet calculation properties (<sheetCalcPr>).
    #
    # @param spec [Hash, Elements::SheetCalculationProperties, nil] Calculation properties hash or value object.
    # @return [Hash, Elements::SheetCalculationProperties, nil]
    # @deprecated Removed in 0.4.0. Use {#sheet_calculation_properties=}.
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::SheetCalculationProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalculationProperties | nil)
    def sheet_calc_properties=(spec)
      Deprecation.warn("WorksheetBuilder#sheet_calc_properties= is deprecated and will be removed in 0.4.0; use sheet_calculation_properties=.")
      self.sheet_calculation_properties = spec
    end

    # Ends the building of the workbook: rows can no longer be added to the sheet.
    #
    # @return [void]
    # @api private
    #: () -> void
    def close
      unless @closed
        DslHelpers.warn_filter_columns(@filter_columns, @filter_letters, @auto_filter)
        DslHelpers.warn_unwritten_groups(@pending_row_attributes.keys)
        check_table_cells if @strict_excel_mode
        @pivot_tables&.each { |pivot| ExcelInput.check_pivot_names(pivot, pivot_field_names(pivot)) } if @strict_excel_mode
      end
      @closed = true
      nil
    end

    #: () -> void
    def check_table_cells
      @tables.each do |table|
        ExcelInput.check_table_header(table) { |row_index| row_values(row_index) }
        ExcelInput.check_table_totals(table) { |row_index| row_values(row_index) }
      end
    end

    # Returns the values of a row for the header of a pivot table: of this sheet, or of another one of the workbook.
    #: (String? sheet, Integer row_index) -> Array[untyped]?
    def pivot_header(sheet, row_index)
      sheet.nil? || sheet.casecmp?(name) ? row_values(row_index) : @sheet_rows&.call(sheet, row_index)
    end

    #: (Hash[Symbol, untyped] pivot) -> Array[String]?
    def pivot_field_names(pivot)
      DslHelpers.pivot_header_names(pivot[:source_ref]) { |sheet, row| pivot_header(sheet, row) }
    end
    private :check_table_cells, :pivot_header, :pivot_field_names

    # Returns the values of the row with a 0-based index, [] for one that was not written.
    #
    # @api private
    #: (Integer row_index) -> Array[untyped]
    def row_values(row_index)
      row = @rows.bsearch { |pending| pending.index >= row_index }
      row&.index == row_index ? row.values : []
    end

    # Names the fields of the pivot tables that were given before the header of their source.
    #
    # @return [void]
    # @api private
    #: () -> void
    def name_pivot_fields
      @pivot_tables&.map! do |pivot|
        names = pivot_field_names(pivot) unless pivot[:field_names]
        names ? DslHelpers.named_pivot_table(pivot, names) : pivot
      end
    end

    # Returns the state of the sheet as it is now, for the workbook to build its rows from.
    #
    # @return [Snapshot]
    # @api private
    #: () -> Snapshot
    def snapshot
      ExcelInput.check_selections(@selection, @freeze_pane, @split_pane) if @strict_excel_mode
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
          hl_hash[ref] = Elements::Hyperlink.new(**entry, ref: ref) unless entry.empty?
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
        tables: @tables.map { |table| table_with_style_flags(table) },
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
      Snapshot.new(frame, @rows, hl_hash, cm_hash, tc_hash, @column_style_clocks.dup, @inline_styles)
    end

    # Internal: returns styles for later processing by WorkbookBuilder
    # @return [Hash{String => StyleBuilder}]
    # @api private
    attr_reader :styles #: Hash[String, StyleBuilder]

    private

    # Returns the style of a row or a column as it is kept. The options of a Hash are read here, so
    # that a mistake raises where it is made, and are copied, so that the caller can change the Hash.
    #: (Symbol key, untyped style, String context) -> untyped
    def given_style(key, style, context)
      DslHelpers.check_style_value(key, style, context)
      return style unless style.is_a?(Hash)

      held = @inline_styles[style]
      unless held
        options = DslHelpers.frozen_options(style)
        builder = StyleBuilder.new("__inline_#{options.hash}")
        builder.__send__(:apply_options_internal!, **options)
        ExcelInput.check_style(builder) if @strict_excel_mode
        held = @inline_styles[options] = [options, builder]
      end
      held[0]
    end

    # The table with the stripe and column flags given next to its style name moved into the style,
    # where the table element holds them. A style that is not a name is left as it is.
    #: (Hash[Symbol, untyped] table) -> Hash[Symbol, untyped]
    def table_with_style_flags(table)
      flags = table.slice(*DslHelpers::TABLE_STYLE_FLAGS)
      style = table[:style]
      return table if flags.empty? || table[:style_info] || style.is_a?(Hash) || style.is_a?(Elements::TableStyleInfo)

      table.merge(style_info: { name: style&.to_s, **flags }.compact)
    end

    # Returns what the built worksheet holds under +reader+ for +held+, the values the builder keeps for it.
    #: (Symbol reader, untyped held) -> untyped
    def held_as(reader, held)
      Elements::Worksheet.new(name: @name, reader => held).public_send(reader)
    end

    #: () -> void
    def check_open!
      raise Error, "The workbook is built: configure sheet '#{@name}' and add its rows inside the block given to Xlsxrb.build" if @closed
    end

    # Returns the worksheet as defined so far. Its cells carry their style names, which
    # the workbook resolves to style indexes when it is built.
    #
    # @return [Elements::Worksheet]
    #: () -> Elements::Worksheet
    def build
      snapshot.worksheet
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

      #: (Integer index, Array[untyped] values, untyped styles, Integer width, (Float | Integer)? height, untyped hidden, bool custom_height, untyped collapsed, Integer? outline_level, untyped style, Integer clock) -> void
      def initialize(index, values, styles, width, height, hidden, custom_height, collapsed, outline_level, style, clock)
        @index = index
        @values = values
        @styles = styles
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
        PendingRow.new(@index, @values, @styles, @width, @height, hidden, @custom_height, collapsed, outline_level, @style, @clock)
      end

      # Returns whether every cell of the row is within Excel's row and column limits.
      #: () -> bool
      def within_limits?
        Elements::Cell.valid_coordinates?(@index, 0) && @width <= 16_384
      end

      # Returns the row's cells with their style names. +number_formats+ holds the number
      # format of each style index, for the cells whose style is one, and +date1904+ selects
      # the date system of their serial numbers.
      #: (?Array[String?] number_formats, ?bool date1904) -> Array[Elements::Cell]
      def named_cells(number_formats = Elements::EMPTY_ARRAY, date1904 = false) # rubocop:disable Style/OptionalBooleanParameter
        values = @values
        styles = @styles
        all_valid = within_limits?
        return unstyled_cells(date1904) if styles.nil? && all_valid

        style_lookup = styles.is_a?(Array)
        cells = [] #: Array[Elements::Cell]
        col_index = 0
        while col_index < @width
          value = col_index < values.size ? values[col_index] : nil
          style = style_lookup ? styles[col_index] : styles
          unless value.nil? && style.nil?
            style = PendingRow.style_index_of(style)
            cells << PendingRow.cell(@index, col_index, value, style, PendingRow.number_format_of(style, number_formats),
                                     all_valid || Elements::Cell.valid_coordinates?(@index, col_index), date1904)
          end
          col_index += 1
        end
        cells
      end

      # Returns the cells of a row without cell styles that is within Excel's limits. Most rows of
      # data are like this, and a text or a number needs none of what PendingRow.cell looks into.
      #: (bool date1904) -> Array[Elements::Cell]
      def unstyled_cells(date1904)
        cells = [] #: Array[Elements::Cell]
        col_index = 0
        while col_index < @width
          value = @values[col_index]
          case value
          when nil then nil
          when String, Integer, Float
            raw_value = if value.is_a?(String)
                          value
                        elsif value.is_a?(Integer) && value >= 0 && value < 65_536
                          Ooxml::WorksheetWriter::INTEGER_STRINGS[value]
                        else
                          value.to_s.freeze
                        end
            cells << Elements::Cell.fast_create(@index, col_index, value, nil, nil, raw_value, nil, date1904)
          else
            cells << PendingRow.cell(@index, col_index, value, nil, nil, true, date1904)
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

      # Returns index 0 for a style name that selects the default cell format, and
      # +style+ itself otherwise.
      #: (untyped style) -> untyped
      def self.style_index_of(style)
        DslHelpers::DEFAULT_STYLE_NAMES.include?(style) ? 0 : style
      end

      # Returns the number format of +style+ when it is an index into +number_formats+.
      #: (untyped style, Array[String?] number_formats) -> String?
      def self.number_format_of(style, number_formats)
        number_formats[style] if style.is_a?(Integer) && style >= 0
      end

      # Returns the serial number that a file stores for a Date or a Time, in the date
      # system that +date1904+ selects, and +value+ itself for anything else.
      #: (untyped value, bool date1904) -> untyped
      def self.stored_value(value, date1904)
        case value
        when Time, DateTime then Ooxml::Utils.datetime_to_serial(value, date1904: date1904)
        when Date then Ooxml::Utils.date_to_serial(value, date1904: date1904)
        else value
        end
      end

      # Returns +formula+ with the cached value that a file stores for it: the serial
      # number of a Date or a Time, and 0, to be calculated on load, when the formula has no cached value.
      #: (Elements::Formula formula, bool date1904) -> Elements::Formula
      def self.stored_formula(formula, date1904)
        cached = formula.cached_value
        return formula.with(cached_value: 0, calculate_always: true) if cached.nil?

        stored = if cached.is_a?(Time)
                   # A Time, or a value that claims to be one, such as ActiveSupport::TimeWithZone.
                   stored_value(Ooxml::WorksheetWriter::TimeLike.to_time(cached), date1904)
                 else
                   stored_value(cached, date1904)
                 end
        stored.equal?(cached) ? formula : formula.with(cached_value: stored)
      end

      # Creates a cell for +value+ with +style+ (a name, an index, or nil), holding what a
      # cell read from the written file holds: an index is the cell's style index alone,
      # and a Date or a Time is its serial number in the date system that +date1904+ selects.
      # +valid_coordinates+ tells whether the cell is within Excel's limits; a valid cell
      # has no errors, so it skips the checks of Cell.new.
      #: (Integer row_index, Integer column_index, untyped value, untyped style, String? format_code, bool valid_coordinates, ?bool date1904) -> Elements::Cell
      def self.cell(row_index, column_index, value, style, format_code, valid_coordinates, date1904 = false) # rubocop:disable Style/OptionalBooleanParameter
        formula = nil
        if value.is_a?(Elements::Formula)
          formula = stored_formula(value, date1904)
          value = formula.cached_value
          valid_coordinates &&= Elements::Cell.valid_value?(value)
        else
          value = stored_value(value, date1904)
        end
        raw_value = Elements::Cell._raw_value_for(value)
        return Elements::Cell.fast_create(row_index, column_index, value, style, formula, raw_value, format_code, date1904) if valid_coordinates

        if style.is_a?(Integer)
          style_index = style
          style = nil
        end
        Elements::Cell.new(row_index: row_index, column_index: column_index, value: value, formula: formula,
                           style: style, style_index: style_index, raw_value: raw_value, number_format: format_code, date1904: date1904)
      end
    end

    # The state of a sheet when its workbook is built: the worksheet without its rows,
    # the pending rows, and the hyperlinks and comments to attach to their cells.
    #
    # @api private
    class Snapshot # :nodoc: all
      # The worksheet with every part except its rows.
      attr_reader :frame #: Elements::Worksheet
      attr_reader :rows #: Array[PendingRow]
      # The style log clock when each column's style was set.
      attr_reader :column_style_clocks #: Hash[Integer, Integer]
      # The styles that rows and columns were given as a Hash: { options => [options, StyleBuilder] }.
      attr_reader :inline_styles #: Hash[untyped, untyped]

      #: (Elements::Worksheet frame, Array[PendingRow] rows, Hash[String, untyped] hyperlinks, Hash[String, untyped] comments, Hash[String, Array[untyped]] threaded_comments, Hash[Integer, Integer] column_style_clocks, Hash[untyped, untyped] inline_styles) -> void
      def initialize(frame, rows, hyperlinks, comments, threaded_comments, column_style_clocks, inline_styles)
        @frame = frame
        @rows = rows
        @column_style_clocks = column_style_clocks
        @inline_styles = inline_styles
        @hyperlinks = hyperlinks
        @comments = comments
        @threaded_comments = threaded_comments
        @links = !(hyperlinks.empty? && comments.empty? && threaded_comments.empty?)
      end

      # Returns whether a row or a column has a style, which its cells without one take.
      #: () -> bool
      def inherited_styles?
        @frame.columns.any?(&:style_index) || @rows.any?(&:style)
      end

      # Returns the worksheet with +rows+, or with the rows' named cells by default.
      # +number_formats+ holds the number format of each style index, for those cells,
      # and +date1904+ selects the date system of their serial numbers.
      #: (?Array[Elements::Row]? rows, ?Array[Elements::Column]? columns, ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?date1904: bool, ?images: Array[Elements::Image]?, ?number_formats: Array[String?]) -> Elements::Worksheet
      def worksheet(rows = nil, columns = nil, styles: nil, date1904: false, images: nil, number_formats: Elements::EMPTY_ARRAY)
        rows ||= @rows.map { |row| row.to_row(attach_links(row.named_cells(number_formats, date1904)), row.style) }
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

  # Builder context for configuring an Excel Table (ListObject) in block form.
  #
  # @api public
  class TableBuilder
    # Initializes a new table builder.
    #
    # @param ref [String, Symbol, nil] Table range (e.g. "A1:D10").
    # @param columns [Array<String, Symbol, Hash{Symbol => Object}, Elements::TableColumn>, nil] Column header names or definition hashes.
    # @param name [String, nil] Table name identifier.
    # @param display_name [String, nil] Table display name.
    # @param style [String, nil] Built-in table style name (e.g. "TableStyleMedium2").
    # @param opts [Hash] Additional table properties.
    # @api public
    #: (?(String | Symbol)? ref, ?columns: Array[untyped]?, ?name: (String | Symbol)?, ?display_name: (String | Symbol)?, ?style: untyped, **untyped opts) -> void
    def initialize(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts)
      @options = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::TABLE_KEYS, context: "TableBuilder")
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
      Elements.frozen_value(@options[:ref])
    end

    # Sets the cell range reference for the table.
    #
    # @param val [String] Cell range reference (e.g. "A1:D10").
    # @return [String]
    # @api public
    #: ((String | Symbol)? val) -> (String | Symbol)?
    def ref=(val)
      @options[:ref] = val.is_a?(Symbol) ? val.to_s : val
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
      end.freeze
    end

    # Sets the column definitions for the table.
    #
    # @param cols [Array<String, Symbol, Hash, Elements::TableColumn>, String, Symbol, Hash, Elements::TableColumn]
    # @return [Array<Object>]
    # @api public
    #: (Array[untyped] | String | Symbol | Hash[Symbol, untyped] | Elements::TableColumn cols) -> Array[untyped]
    def columns=(cols)
      cols = DslHelpers.rename_table_columns(cols, "TableBuilder#columns=")
      @options[:columns] = cols.nil? || cols.is_a?(Array) ? cols : [cols]
    end

    # Appends a single column name or column definition.
    #
    # @param col [String, Hash, Symbol] Column header name or definition.
    # @param opts [Hash] Column options (e.g. totals_row_function, totals_row_label, formula, totals_row_formula).
    # @return [void]
    # @api public
    #: (String | Symbol | Hash[Symbol, untyped] col, **untyped opts) -> void
    def column(col, **opts)
      opts = DslHelpers.rename_table_columns(opts, "TableBuilder#column")
      col = DslHelpers.rename_table_columns(col, "TableBuilder#column")
      validated_opts = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::TABLE_COLUMN_KEYS, context: "TableBuilder#column", renamed: DslHelpers::TABLE_COLUMN_KEYWORDS)
      col_spec = if col.is_a?(Hash)
                   validated_col = DslHelpers.validate_allowed_keywords(col, allowed: DslHelpers::TABLE_COLUMN_KEYS, context: "TableBuilder#column", renamed: DslHelpers::TABLE_COLUMN_KEYWORDS)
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
    # @param formula [String] The formula for the calculated column (e.g. "[@Qty]*[@Price]"). A reference
    #   to the row of the formula in this short form is written as the file holds it
    #   ("Table1[[#This Row],[Qty]]"), and a loaded table returns that form.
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
      Elements.frozen_value(@options[:name])
    end

    # Sets the internal name identifier of the table.
    #
    # @param val [String] Table name identifier.
    # @return [String]
    # @api public
    #: (String? val) -> String?
    def name=(val)
      @options[:name] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the table display name used in structured formulas.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def display_name
      Elements.frozen_value(@options[:display_name])
    end

    # Sets the table display name used in structured formulas.
    #
    # @param val [String] Table display name.
    # @return [String]
    # @api public
    #: (String? val) -> String?
    def display_name=(val)
      @options[:display_name] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the style of the table as it was given: the name of a table style, or the name and the flags of the style.
    #
    # @return [String, Hash{Symbol => Object}, Elements::TableStyleInfo, nil]
    # @api public
    #: () -> (String | Hash[Symbol, untyped] | Elements::TableStyleInfo)?
    def style_info
      Elements.frozen_value(@options[:style_info])
    end

    # Sets the style of the table.
    #
    # @param val [String, Hash{Symbol => Object}, Elements::TableStyleInfo, nil] The name of a table style (e.g. "TableStyleMedium2"),
    #   or the name and the flags of the style (e.g. +{ name: "TableStyleMedium2", show_row_stripes: false, show_first_column: true }+).
    # @return [String, Hash{Symbol => Object}, Elements::TableStyleInfo, nil]
    # @api public
    #: ((String | Hash[Symbol, untyped] | Elements::TableStyleInfo)? val) -> (String | Hash[Symbol, untyped] | Elements::TableStyleInfo)?
    def style_info=(val)
      @options[:style_info] = val
    end

    # Returns the built-in Excel table style name (e.g. "TableStyleMedium2").
    #
    # @return [String, nil]
    # @deprecated Removed in 0.4.0. Use {#style_info}.
    # @api public
    #: () -> String?
    def style
      Deprecation.warn("TableBuilder#style is deprecated and will be removed in 0.4.0; use style_info.")
      Elements.frozen_value(@options[:style])
    end

    # Sets the built-in Excel table style name.
    #
    # @param val [String] Built-in table style name.
    # @return [String]
    # @deprecated Removed in 0.4.0. Use {#style_info=}.
    # @api public
    #: (String val) -> String
    def style=(val)
      Deprecation.warn("TableBuilder#style= is deprecated and will be removed in 0.4.0; use style_info=.")
      @options[:style] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns whether alternating row stripes are shown.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info}.
    # @api public
    #: () -> bool
    def show_row_stripes?
      Deprecation.warn("TableBuilder#show_row_stripes? is deprecated and will be removed in 0.4.0; use style_info.")
      @options[:show_row_stripes] ? true : false
    end

    # Sets whether alternating row stripes are shown.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info=} with a Hash (e.g. +{ name: "TableStyleMedium2", show_row_stripes: true }+).
    # @api public
    #: (bool val) -> bool
    def show_row_stripes=(val)
      Deprecation.warn("TableBuilder#show_row_stripes= is deprecated and will be removed in 0.4.0; use style_info= with a Hash that has show_row_stripes.")
      @options[:show_row_stripes] = val.nil? ? false : val
    end

    # Returns whether alternating column stripes are shown.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info}.
    # @api public
    #: () -> bool
    def show_column_stripes?
      Deprecation.warn("TableBuilder#show_column_stripes? is deprecated and will be removed in 0.4.0; use style_info.")
      @options[:show_column_stripes] ? true : false
    end

    # Sets whether alternating column stripes are shown.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info=} with a Hash (e.g. +{ name: "TableStyleMedium2", show_column_stripes: true }+).
    # @api public
    #: (bool val) -> bool
    def show_column_stripes=(val)
      Deprecation.warn("TableBuilder#show_column_stripes= is deprecated and will be removed in 0.4.0; use style_info= with a Hash that has show_column_stripes.")
      @options[:show_column_stripes] = val.nil? ? false : val
    end

    # Returns whether special formatting is applied to the first column.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info}.
    # @api public
    #: () -> bool
    def show_first_column?
      Deprecation.warn("TableBuilder#show_first_column? is deprecated and will be removed in 0.4.0; use style_info.")
      @options[:show_first_column] ? true : false
    end

    # Sets whether special formatting is applied to the first column.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info=} with a Hash (e.g. +{ name: "TableStyleMedium2", show_first_column: true }+).
    # @api public
    #: (bool val) -> bool
    def show_first_column=(val)
      Deprecation.warn("TableBuilder#show_first_column= is deprecated and will be removed in 0.4.0; use style_info= with a Hash that has show_first_column.")
      @options[:show_first_column] = val.nil? ? false : val
    end

    # Returns whether special formatting is applied to the last column.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info}.
    # @api public
    #: () -> bool
    def show_last_column?
      Deprecation.warn("TableBuilder#show_last_column? is deprecated and will be removed in 0.4.0; use style_info.")
      @options[:show_last_column] ? true : false
    end

    # Sets whether special formatting is applied to the last column.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#style_info=} with a Hash (e.g. +{ name: "TableStyleMedium2", show_last_column: true }+).
    # @api public
    #: (bool val) -> bool
    def show_last_column=(val)
      Deprecation.warn("TableBuilder#show_last_column= is deprecated and will be removed in 0.4.0; use style_info= with a Hash that has show_last_column.")
      @options[:show_last_column] = val.nil? ? false : val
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
      @options[:totals_row_count] = DslHelpers.integer_option("TableBuilder#totals_row_count=", val)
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
      @options[:header_row_count] = DslHelpers.flag_option("TableBuilder#header_row_shown=", val) ? 1 : 0
    end

    # Returns whether the table's totals row is shown (`totalsRowShown`).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def totals_row_shown?
      return (@options[:totals_row_shown] ? true : false) if @options.key?(:totals_row_shown) && !@options[:totals_row_shown].nil?

      rc = @options[:totals_row_count]
      rc ? rc.positive? : false
    end

    # Sets whether the table's totals row is shown (`totalsRowShown`).
    #
    # @param val [Boolean, nil] Whether to show the totals row, or nil to inherit default behavior.
    # @return [Boolean, nil]
    # @api public
    #: (bool? val) -> bool?
    def totals_row_shown=(val)
      val.nil? ? @options.delete(:totals_row_shown) : @options[:totals_row_shown] = val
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
      @options[:auto_filter] = DslHelpers.flag_option("TableBuilder#auto_filter=", val)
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
      allow_blank hide_drop_down ime_mode show_input_message
      show_error_message error_style error_title error
      prompt_title prompt
    ].freeze
    private_constant :ALLOWED_KEYS

    # Initializes a new data validation builder.
    #
    # @param sqref [String, Symbol, nil] Target cell or range reference.
    # @param opts [Hash] Additional validation properties.
    # @api public
    #: (?(String | Symbol)? sqref, **untyped opts) -> void
    def initialize(sqref = nil, **opts)
      validated = DslHelpers.validate_allowed_keywords(opts, allowed: ALLOWED_KEYS, context: "DataValidationBuilder#initialize")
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
      Elements.frozen_value(@options[:sqref])
    end

    # Sets the target cell or range reference.
    #
    # @param val [String] Target cell or range reference.
    # @return [String]
    # @api public
    #: ((String | Symbol)? val) -> (String | Symbol)?
    def sqref=(val)
      @options[:sqref] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the target column selector for this rule.
    #
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: () -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns
      Elements.frozen_value(@options[:columns])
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
      Elements.frozen_value(@options[:rows])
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
      Elements.frozen_value(@options[:except_rows])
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
      Elements.frozen_value(@options[:list])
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
    # @return [String, Numeric, Date, Time, nil]
    # @api public
    #: () -> (String | Numeric | Date | Time | _TimeLike | nil)
    def formula1
      Elements.frozen_value(@options[:formula1])
    end

    # Sets the primary formula or lower bound expression.
    #
    # @param val [String, Numeric, Date, Time, nil] Primary formula or bound.
    # @return [String, Numeric, Date, Time, nil]
    # @api public
    #: (String | Numeric | Date | Time | _TimeLike | nil val) -> (String | Numeric | Date | Time | _TimeLike | nil)
    def formula1=(val)
      @options[:formula1] = val
    end

    # Returns the secondary formula or upper bound expression.
    #
    # @return [String, Numeric, Date, Time, nil]
    # @api public
    #: () -> (String | Numeric | Date | Time | _TimeLike | nil)
    def formula2
      Elements.frozen_value(@options[:formula2])
    end

    # Sets the secondary formula or upper bound expression.
    #
    # @param val [String, Numeric, Date, Time, nil] Secondary formula or upper bound.
    # @return [String, Numeric, Date, Time, nil]
    # @api public
    #: (String | Numeric | Date | Time | _TimeLike | nil val) -> (String | Numeric | Date | Time | _TimeLike | nil)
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
      @options[:allow_blank] = val
    end

    # Returns whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def hide_drop_down?
      @options[:hide_drop_down] ? true : false
    end

    # Sets whether in-cell list dropdown arrows are suppressed (`showDropDown="1"` in OOXML).
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def hide_drop_down=(val)
      @options[:hide_drop_down] = val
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
      @options[:show_input_message] = val
    end

    # Returns whether the error alert dialog is shown on invalid input, which keeps the value out of the
    # cell unless +error_style+ is +:warning+ or +:information+. It is shown for a rule with a type, a list,
    # or an error message, unless it is set to false.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_error_message?
      DslHelpers.refuses_values?(@options)
    end

    # Sets whether the error alert dialog is shown on invalid input.
    #
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def show_error_message=(val)
      @options[:show_error_message] = val
    end

    # Returns the error alert dialog title.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def error_title
      Elements.frozen_value(@options[:error_title])
    end

    # Sets the error alert dialog title.
    #
    # @param val [String] Error dialog title.
    # @return [String]
    # @api public
    #: (String val) -> String
    def error_title=(val)
      @options[:error_title] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the error alert dialog message body (canonical name matching {Elements::DataValidation#error}).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def error
      Elements.frozen_value(@options[:error])
    end

    # Sets the error alert dialog message body.
    #
    # @param val [String] Error dialog message body.
    # @return [String]
    # @api public
    #: (String val) -> String
    def error=(val)
      @options[:error] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the input prompt tooltip title.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def prompt_title
      Elements.frozen_value(@options[:prompt_title])
    end

    # Sets the input prompt tooltip title.
    #
    # @param val [String] Prompt tooltip title.
    # @return [String]
    # @api public
    #: (String val) -> String
    def prompt_title=(val)
      @options[:prompt_title] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the input prompt tooltip body text (canonical name matching {Elements::DataValidation#prompt}).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def prompt
      Elements.frozen_value(@options[:prompt])
    end

    # Sets the input prompt tooltip body text.
    #
    # @param val [String] Prompt tooltip body text.
    # @return [String]
    # @api public
    #: (String val) -> String
    def prompt=(val)
      @options[:prompt] = val.is_a?(Symbol) ? val.to_s : val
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
    # @param sqref [String, Symbol, nil] Target cell or range reference.
    # @param opts [Hash] Additional conditional formatting properties.
    # @api public
    #: (?(String | Symbol)? sqref, **untyped opts) -> void
    def initialize(sqref = nil, **opts)
      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::CONDITIONAL_FORMAT_KEYS, context: "ConditionalFormatBuilder", changes: DslHelpers::CONDITIONAL_FORMAT_KEYWORDS)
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
      Elements.frozen_value(@options[:sqref])
    end

    # Sets the target cell or range reference.
    #
    # @param val [String] Target cell or range reference.
    # @return [String]
    # @api public
    #: ((String | Symbol)? val) -> (String | Symbol)?
    def sqref=(val)
      @options[:sqref] = val.is_a?(Symbol) ? val.to_s : val
    end

    # Returns the target column selector for this rule.
    #
    # @return [Integer, String, Symbol, Range, Array, nil]
    # @api public
    #: () -> (Integer | String | Symbol | Range[untyped] | Array[untyped] | nil)
    def columns
      Elements.frozen_value(@options[:columns])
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
      Elements.frozen_value(@options[:rows])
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
      Elements.frozen_value(@options[:except_rows])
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

    # Returns the formulas or operands of the rule as they were given: what {#formulas=} or the
    # keyword +formulas:+ set, and otherwise what +formula:+ set.
    #
    # @return [String, Numeric, Date, Time, Array<String, Numeric, Date, Time>, nil]
    # @api public
    #: () -> (String | Numeric | Date | Time | _TimeLike | Array[String | Numeric | Date | Time | _TimeLike] | nil)
    def formulas
      Elements.frozen_value(@options.fetch(:formulas) { @options[:formula] })
    end

    # Sets the formulas or operands of the rule.
    #
    # One formula needs no Array: <tt>cf.formulas = "100"</tt> is <tt>cf.formulas = ["100"]</tt>.
    #
    # @param val [String, Numeric, Date, Time, Array<String, Numeric, Date, Time>, nil] One formula, or a list of them.
    # @return [String, Numeric, Date, Time, Array<String, Numeric, Date, Time>, nil]
    # @api public
    #: (String | Numeric | Date | Time | _TimeLike | Array[String | Numeric | Date | Time | _TimeLike] | nil val) -> (String | Numeric | Date | Time | _TimeLike | Array[String | Numeric | Date | Time | _TimeLike] | nil)
    def formulas=(val)
      @options[:formulas] = val
    end

    # Returns the formula or operand expression(s) for the rule.
    #
    # @return [String, Numeric, Array<String, Numeric>, nil]
    # @deprecated Removed in 0.4.0. Use {#formulas}.
    # @api public
    #: () -> (String | Numeric | Array[String | Numeric] | nil)
    def formula
      Deprecation.warn("ConditionalFormatBuilder#formula is deprecated and will be removed in 0.4.0; use formulas.")
      Elements.frozen_value(@options[:formula])
    end

    # Sets the formula or operand expression(s) for the rule.
    #
    # @param val [String, Numeric, Array<String, Numeric>, nil] Formula expression(s).
    # @return [String, Numeric, Array<String, Numeric>, nil]
    # @deprecated Removed in 0.4.0. Use {#formulas=}.
    # @api public
    #: (String | Numeric | Array[String | Numeric] | nil val) -> (String | Numeric | Array[String | Numeric] | nil)
    def formula=(val)
      Deprecation.warn("ConditionalFormatBuilder#formula= is deprecated and will be removed in 0.4.0; use formulas=.")
      @options[:formula] = val
    end

    # Returns the font styling options Hash for matching cells.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def font
      Elements.frozen_value(@options[:font])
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
      Elements.frozen_value(@options[:fill])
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
      Elements.frozen_value(@options[:fill_color])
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
      Elements.frozen_value(@options[:font_color])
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
      @options[:bold] = DslHelpers.flag_option("ConditionalFormatBuilder#bold=", val)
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
      @options[:italic] = DslHelpers.flag_option("ConditionalFormatBuilder#italic=", val)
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
      Elements.frozen_value(@options[:font_name])
    end

    # Sets the font family name for matching cells.
    #
    # @param val [String] Font family name.
    # @return [String]
    # @api public
    #: (String val) -> String
    def font_name=(val)
      @options[:font_name] = val.is_a?(Symbol) ? val.to_s : val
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
      @options[:stop_if_true] = val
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
      @options[:pivot] = val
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
      @options[:priority] = DslHelpers.integer_option("ConditionalFormatBuilder#priority=", val)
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
      @options[:above_average] = DslHelpers.flag_option("ConditionalFormatBuilder#above_average=", val)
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
      @options[:equal_average] = val
    end

    # Returns the number of standard deviations from the mean for :above_average rules.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def standard_deviation
      @options[:std_dev]
    end

    # Sets the number of standard deviations from the mean for :above_average rules.
    #
    # @param val [Integer] Standard deviation count.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def standard_deviation=(val)
      @options[:std_dev] = DslHelpers.integer_option("ConditionalFormatBuilder#standard_deviation=", val)
    end

    # Returns the number of standard deviations from the mean for :above_average rules.
    #
    # @return [Integer, nil]
    # @deprecated Removed in 0.4.0. Use {#standard_deviation}.
    # @api public
    #: () -> Integer?
    def std_dev
      Deprecation.warn("ConditionalFormatBuilder#std_dev is deprecated and will be removed in 0.4.0; use standard_deviation.")
      standard_deviation
    end

    # Sets the number of standard deviations from the mean for :above_average rules.
    #
    # @param val [Integer] Standard deviation count.
    # @return [Integer]
    # @deprecated Removed in 0.4.0. Use {#standard_deviation=}.
    # @api public
    #: (Integer val) -> Integer
    def std_dev=(val)
      Deprecation.warn("ConditionalFormatBuilder#std_dev= is deprecated and will be removed in 0.4.0; use standard_deviation=.")
      self.standard_deviation = val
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
      @options[:rank] = DslHelpers.integer_option("ConditionalFormatBuilder#rank=", val)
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
      @options[:percent] = val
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
      @options[:bottom] = val
    end

    # Returns the target text pattern for text-matching rules.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def text
      Elements.frozen_value(@options[:text])
    end

    # Sets the target text pattern for text-matching rules.
    #
    # @param val [String] Target text substring.
    # @return [String]
    # @api public
    #: (String val) -> String
    def text=(val)
      @options[:text] = val.is_a?(Symbol) ? val.to_s : val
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
      Elements.frozen_value(@options[:color_scale])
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
    # @deprecated Removed in 0.4.0. Use {#color_scale}.
    # @api public
    #: () -> Array[String | Hash[Symbol, untyped]]?
    def colors
      Deprecation.warn("ConditionalFormatBuilder#colors is deprecated and will be removed in 0.4.0; use color_scale.")
      Elements.frozen_value(@options[:colors])
    end

    # Sets the color scale color stops array shorthand (`colors:`).
    #
    # @param val [Array<String, Hash{Symbol => Object}>, nil] Color stops.
    # @return [Array<String, Hash{Symbol => Object}>, nil]
    # @deprecated Removed in 0.4.0. Use {#color_scale=} with +colors:+.
    # @api public
    #: (Array[String | Hash[Symbol, untyped]]? val) -> Array[String | Hash[Symbol, untyped]]?
    def colors=(val)
      Deprecation.warn("ConditionalFormatBuilder#colors= is deprecated and will be removed in 0.4.0; use color_scale = { colors: }.")
      @options[:colors] = val
    end

    # Returns the data bar configuration Hash.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def data_bar
      Elements.frozen_value(@options[:data_bar])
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
    # @deprecated Removed in 0.4.0. Use {#data_bar}.
    # @api public
    #: () -> (String | Hash[Symbol, untyped] | nil)
    def color
      Deprecation.warn("ConditionalFormatBuilder#color is deprecated and will be removed in 0.4.0; use data_bar.")
      Elements.frozen_value(@options[:color])
    end

    # Sets the data bar fill color shorthand (`color:`).
    #
    # @param val [String, Hash{Symbol => Object}, nil] Color value or color hash.
    # @return [String, Hash{Symbol => Object}, nil]
    # @deprecated Removed in 0.4.0. Use {#data_bar=} with +color:+.
    # @api public
    #: (String | Hash[Symbol, untyped] | nil val) -> (String | Hash[Symbol, untyped] | nil)
    def color=(val)
      Deprecation.warn("ConditionalFormatBuilder#color= is deprecated and will be removed in 0.4.0; use data_bar = { color: }.")
      @options[:color] = val
    end

    # Returns the icon set configuration Hash.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def icon_set
      Elements.frozen_value(@options[:icon_set])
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
    # @deprecated Removed in 0.4.0. Use {#icon_set}.
    # @api public
    #: () -> Symbol?
    def icon_style
      Deprecation.warn("ConditionalFormatBuilder#icon_style is deprecated and will be removed in 0.4.0; use icon_set.")
      @options[:icon_style]
    end

    # Sets the icon set preset style shorthand (`icon_style:`).
    #
    # @param val [Symbol, nil] Icon set style (e.g. :three_arrows, :four_arrows).
    # @return [Symbol, nil]
    # @deprecated Removed in 0.4.0. Use {#icon_set=} with +icon_style:+.
    # @api public
    #: (Symbol? val) -> Symbol?
    def icon_style=(val)
      Deprecation.warn("ConditionalFormatBuilder#icon_style= is deprecated and will be removed in 0.4.0; use icon_set = { icon_style: }.")
      @options[:icon_style] = Elements::Enums.normalize_input!(:cf_icon_set, val, name: :icon_style)
    end

    # Returns the differential formatting options Hash (`dxf`).
    #
    # A format that holds a font, a fill, or both warns when the rule is added: 0.4.0 takes these
    # through {#font=} and {#fill=}.
    #
    # @return [Hash{Symbol => Object}, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    def dxf
      Elements.frozen_value(@options[:dxf])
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
    def differential_format_id
      @options[:dxf_id]
    end

    # Sets the differential format identifier (dxfId).
    #
    # @param val [Integer] Differential format ID.
    # @return [Integer]
    # @api public
    #: (Integer val) -> Integer
    def differential_format_id=(val)
      @options[:dxf_id] = DslHelpers.integer_option("ConditionalFormatBuilder#differential_format_id=", val)
    end

    # Gets the differential format identifier (dxfId).
    #
    # @return [Integer, nil]
    # @deprecated Removed in 0.4.0. Use {#differential_format_id}.
    # @api public
    #: () -> Integer?
    def dxf_id
      Deprecation.warn("ConditionalFormatBuilder#dxf_id is deprecated and will be removed in 0.4.0; use differential_format_id.")
      differential_format_id
    end

    # Sets the differential format identifier (dxfId).
    #
    # @param val [Integer] Differential format ID.
    # @return [Integer]
    # @deprecated Removed in 0.4.0. Use {#differential_format_id=}.
    # @api public
    #: (Integer val) -> Integer
    def dxf_id=(val)
      Deprecation.warn("ConditionalFormatBuilder#dxf_id= is deprecated and will be removed in 0.4.0; use differential_format_id=.")
      self.differential_format_id = val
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
