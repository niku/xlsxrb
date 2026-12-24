# frozen_string_literal: true

# rbs_inline: enabled

require "tempfile"
require_relative "style_builder"
require_relative "chart_builder"
require_relative "dsl_helpers"
require_relative "worksheet_builder"
require_relative "ooxml/writer"
require_relative "ooxml/worksheet_writer"
require_relative "ooxml/workbook_writer"

module Xlsxrb
  # High-performance streaming writer that outputs XLSX files with O(1) constant memory.
  #
  # @example Streaming write using StreamWriter
  #   Xlsxrb.write("output.xlsx") do |writer|
  #     writer.sheet("Sales") do |s|
  #       s.row(["Item", "Price"])
  #       s.row(["Coffee", 3.50])
  #     end
  #   end
  #
  # @api public
  class StreamWriter
    OMITTED = Object.new.freeze
    private_constant :OMITTED

    # @return [String, nil] Name of the currently active worksheet.
    # @api private
    attr_reader :current_sheet #: String?

    # Returns whether the shared strings table is enabled.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def shared_strings?
      @shared_strings ? true : false
    end

    # @return [Integer] The ZIP deflate compression level (0..9).
    attr_reader :compression_level #: Integer

    # @return [Hash{String => StyleBuilder}]
    # @api private
    attr_reader :styles #: Hash[String, StyleBuilder]

    # Initializes a streaming writer context.
    #
    # @param target [String, Pathname, IO, StringIO] Destination file path or writable IO stream.
    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel specification limits.
    # @param default_font [String, Hash, Elements::Font, nil] Optional default font name, options Hash (e.g. `{ name: "Arial", size: 12 }`), or {Elements::Font}.
    # @param shared_strings [Boolean] Whether to intern strings into a shared strings table (`xl/sharedStrings.xml`).
    #   When set to `false`, strings are written directly as inline strings (`<c t="inlineStr">`), maintaining flat
    #   $O(1)$ constant memory regardless of row count or unique string cardinality. Note that disabling shared strings
    #   may slightly increase archive size (typically 3-5%) on datasets with high repetition.
    # @param compression_level [Integer, nil] ZIP deflate compression level (0..9, or Zlib::DEFAULT_COMPRESSION
    #   for zlib's level 6). Defaults to {Xlsxrb::DEFAULT_COMPRESSION_LEVEL}. Higher levels write smaller files more slowly;
    #   level 0 stores entries without compression. See docs/adr/0009-default-zip-compression-level.md.
    #: (String | Pathname | IO | StringIO | _Writable target, ?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?, ?shared_strings: bool, ?compression_level: Integer | nil) -> void
    def initialize(target, strict_excel_mode: true, default_font: nil, shared_strings: true, compression_level: DEFAULT_COMPRESSION_LEVEL)
      target = target.to_s if defined?(Pathname) && target.is_a?(Pathname)
      @target = target
      @strict_excel_mode = strict_excel_mode
      @shared_strings = shared_strings ? true : false
      @compression_level = compression_level || DEFAULT_COMPRESSION_LEVEL
      @io = target.is_a?(String) ? File.open(target, "wb") : target
      @owns_io = target.is_a?(String)
      @zip = Ooxml::ZipWriter.new(@io, compression_level: @compression_level)
      @closed = false
      if @shared_strings
        @sst = []
        @sst_index = {}
      else
        @sst = nil
        @sst_index = nil
      end
      @sheets = []
      @sheet_proxies = {} # sheet name => the WorksheetProxy that sheet and [] return
      @current_sheet = nil
      @current_sheet_index = 0
      @current_row_index = 0
      @sheet_entry_started = false
      @current_row_writer = nil
      @current_columns = []
      @current_column_style_names = {} # column index => style name, for date style variants
      @current_charts = []
      @current_hyperlinks = []
      @current_auto_filter = nil
      @current_filter_columns = {}
      @current_sort_state = nil
      @current_data_validations = []
      @current_conditional_formats = []
      @current_tables = []
      @seen_table_names = {}
      @seen_table_display_names = {}
      @current_pivot_tables = []
      @current_sparkline_groups = []
      @current_comments = []
      @current_threaded_comments = []
      @current_merge_cells = []
      @current_merge_index = DslHelpers::MergeRangeIndex.new
      @current_table_index = DslHelpers::MergeRangeIndex.new
      @current_freeze_pane = nil
      @current_split_pane = nil
      @current_selection = nil
      @current_page_margins = nil
      @current_page_setup = {}
      @current_header_footer = {}
      @current_print_options = {}
      @current_sheet_protection = nil
      @current_images = []
      @current_shapes = []
      @current_sheet_properties = {}
      @current_sheet_format = {}
      @current_sheet_view = {}
      @current_row_breaks = []
      @current_col_breaks = []
      @current_protected_ranges = []
      @current_cell_watches = []
      @current_ignored_errors = []
      @current_phonetic_properties = nil
      @current_sheet_calc_pr = nil
      @current_background_image = nil
      @current_header_footer_images = []
      @current_print_area = nil
      @current_print_titles = nil
      @current_row_outline_level = nil
      @current_row_collapsed = false
      @current_row_hidden = false
      @current_cells = {}
      @styles = {} # { style_name => StyleBuilder }
      normalized_font = default_font.is_a?(Elements::Font) ? default_font.to_h.compact : default_font
      @style_writer = Ooxml::Writer.new(default_font: normalized_font)
      @style_name_to_id = {}
      @has_named_cell_styles = false
      @time_like_style_ids = {} # cell style id or column style name => style id for Time-like values, see time_like_style_id
      style("__xlsxrb_date", number_format: DslHelpers::DATE_NUMBER_FORMAT)
      style("__xlsxrb_time", number_format: DslHelpers::TIME_NUMBER_FORMAT)
      # Workbook-level settings
      @defined_names = []
      @core_properties = {}
      @app_properties = {}
      @custom_properties = []
      @workbook_protection = nil
      @workbook_properties = { update_links: :never }
      @workbook_view = {}
      @calc_properties = {}
      @active_sheet = nil
      @first_sheet = nil
    end

    # Gets the active worksheet tab in the workbook window.
    #
    # @return [String, Symbol, Integer, nil]
    # @api public
    attr_reader :active_sheet #: (String | Symbol | Integer | nil)

    # Sets the active worksheet tab in the workbook window.
    #
    # @param value [String, Symbol, Integer, nil] Sheet name or 0-based sheet index.
    # @return [String, Symbol, Integer, nil]
    # @api public
    #: ((String | Symbol | Integer)? value) -> (String | Symbol | Integer | nil)
    def active_sheet=(value)
      @active_sheet = value
      if value.is_a?(Integer)
        @workbook_view[:active_sheet_index] = value
      else
        @workbook_view.delete(:active_sheet_index)
      end
      value
    end

    # Gets the first sheet tab visible in the sheet tab scroll area.
    #
    # @return [String, Symbol, Integer, nil]
    # @api public
    attr_reader :first_sheet #: (String | Symbol | Integer | nil)

    # Sets the first sheet tab visible in the sheet tab scroll area.
    #
    # @param value [String, Symbol, Integer, nil] Sheet name or 0-based sheet index.
    # @return [String, Symbol, Integer, nil]
    # @api public
    #: ((String | Symbol | Integer)? value) -> (String | Symbol | Integer | nil)
    def first_sheet=(value)
      @first_sheet = value
      if value.is_a?(Integer)
        @workbook_view[:first_sheet_index] = value
      else
        @workbook_view.delete(:first_sheet_index)
      end
      value
    end

    # Sets whether sheet tabs are visible in the workbook window.
    #
    # @param visible [Boolean, nil]
    # @return [Boolean, nil]
    # @api public
    #: (bool? visible) -> bool?
    def show_sheet_tabs=(visible)
      @workbook_view[:show_sheet_tabs] = visible
      visible
    end

    # Returns whether sheet tabs are visible in the workbook window.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def show_sheet_tabs?
      @workbook_view[:show_sheet_tabs] != false
    end

    # Ratio between the sheet tabs bar and the horizontal scroll bar (0-1000).
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def tab_ratio
      @workbook_view[:tab_ratio]
    end

    # Sets the ratio between the sheet tabs bar and the horizontal scroll bar (0-1000).
    #
    # @param ratio [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Integer? ratio) -> Integer?
    def tab_ratio=(ratio)
      @workbook_view[:tab_ratio] = ratio
      ratio
    end

    # Configures or queries workbook-level properties.
    #
    # When called with no arguments, returns the {Elements::WorkbookProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # Set +date1904:+ before the first sheet: the dates of a sheet are written as serials of
    # the date system in force when the sheet starts.
    #
    # @param opts [Hash] Workbook properties map.
    # @return [Elements::WorkbookProperties, void]
    # @raise [Xlsxrb::Error] If +date1904:+ changes after a sheet is started.
    # @api public
    #: () -> Elements::WorkbookProperties
    #: (**untyped opts) -> void
    def workbook_properties(**opts)
      return Elements::WorkbookProperties.new(**@workbook_properties) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, opts)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      check_date1904_before_sheets!(validated.fetch(:date1904, @workbook_properties[:date1904]))
      @workbook_properties.merge!(validated)
      nil
    end

    # Sets workbook-level properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @raise [Xlsxrb::Error] If +date1904+ changes after a sheet is started.
    # @api public
    #: (untyped props) -> void
    def workbook_properties=(props)
      h = props.respond_to?(:to_h) ? props.to_h : (props || {})
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, h)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      check_date1904_before_sheets!(validated[:date1904])
      @workbook_properties = validated
      nil
    end

    # Configures or queries workbook window and tab view settings (<workbookView>).
    #
    # When called with no arguments, returns the {Elements::WorkbookView} value object.
    # When called with keyword options, configures view settings and returns nil.
    #
    # @param opts [Hash] Workbook view options map.
    # @return [Elements::WorkbookView, void]
    # @api public
    #: () -> Elements::WorkbookView
    #: (**untyped opts) -> void
    def workbook_view(**opts)
      return Elements::WorkbookView.new(**@workbook_view) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookView, opts)
      @workbook_view.merge!(validated)
      @active_sheet = validated[:active_sheet_index] if validated.key?(:active_sheet_index)
      @first_sheet = validated[:first_sheet_index] if validated.key?(:first_sheet_index)
      nil
    end

    # Sets workbook window and tab view settings.
    #
    # @param view [Hash, Elements::MetadataRecord]
    # @return [void]
    # @api public
    #: (untyped view) -> void
    def workbook_view=(view)
      h = view.respond_to?(:to_h) ? view.to_h : (view || {})
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookView, h)
      @workbook_view = validated
      @active_sheet = @workbook_view[:active_sheet_index]
      @first_sheet = @workbook_view[:first_sheet_index]
      nil
    end

    # Configures or queries workbook calculation properties (<calcPr>).
    #
    # When called with no arguments, returns the {Elements::CalcProperties} value object.
    # When called with keyword options, configures calculation properties and returns nil.
    #
    # @param opts [Hash] Workbook calculation properties map.
    # @return [Elements::CalcProperties, void]
    # @api public
    #: () -> Elements::CalcProperties
    #: (**untyped opts) -> void
    def calc_properties(**opts)
      return Elements::CalcProperties.new(**@calc_properties) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::CalcProperties, opts)
      @calc_properties.merge!(validated)
      nil
    end

    # Sets workbook calculation properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @api public
    #: (untyped props) -> void
    def calc_properties=(props)
      h = props.respond_to?(:to_h) ? props.to_h : (props || {})
      validated = DslHelpers.validate_strict_keywords(Elements::CalcProperties, h)
      @calc_properties = validated
      nil
    end

    # Defines or configures a named cell style.
    #
    # @param name [String, Symbol] The name of the style.
    # @param opts [Hash] Style options (e.g. bold: true, fill_color: "FF0000").
    # @yield [style_builder]
    # @yieldparam style_builder [Xlsxrb::StyleBuilder]
    # @return [nil] Configure the style with options or in the block.
    #: (String | Symbol name, **untyped opts) ?{ (StyleBuilder) -> void } -> nil
    def style(name, **opts)
      check_open!
      style_name = name.to_s
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      @styles[style_name] = style_builder

      # Register immediately with low-level style writer
      @style_name_to_id[style_name] = style_builder.register_with(@style_writer)
      # Date and time variants of an earlier definition do not apply to this one.
      @style_name_to_id.delete("#{style_name}__xlsxrb_date")
      @style_name_to_id.delete("#{style_name}__xlsxrb_time")
      # Column styles of the current sheet that use this name resolve to the new id.
      @current_row_writer&.forget_column_style_ids
      @time_like_style_ids.clear
      nil
    end

    # Defines a workbook-level named cell style (<cellStyle> / <cellStyleXfs>) visible in
    # Excel's Cell Styles gallery. The style name can also be referenced in `cell_styles:`
    # on rows or columns.
    #
    # @param name [String, Symbol] Display name of the cell style.
    # @param builtin_id [Integer, nil] Optional Excel built-in style ID (e.g. 16 for Heading 1).
    # @param i_level [Integer, nil] Optional outline level for built-in heading/outline styles.
    # @param hidden [Boolean, nil] Whether to hide the style from Excel's style gallery UI.
    # @param custom_builtin [Boolean, nil] Whether this overrides a built-in style definition.
    # @param opts [Hash] Style options accepted by {StyleBuilder}.
    # @yield [style_builder]
    # @yieldparam style_builder [Xlsxrb::StyleBuilder]
    # @return [void]
    # @api public
    #: (String | Symbol name, ?builtin_id: Integer?, ?i_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?, **untyped opts) ?{ (StyleBuilder) -> void } -> void
    def cell_style(name, builtin_id: nil, i_level: nil, hidden: nil, custom_builtin: nil, **opts)
      check_open!
      style_name = name.to_s
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      _, style_id = StyleBuilder.register_named_cell_style(
        style_builder, @style_writer,
        name: style_name,
        builtin_id: builtin_id,
        i_level: i_level,
        hidden: hidden,
        custom_builtin: custom_builtin
      )
      @styles[style_name] = style_builder
      @style_name_to_id[style_name] = style_id
      @style_name_to_id.delete("#{style_name}__xlsxrb_date")
      @style_name_to_id.delete("#{style_name}__xlsxrb_time")
      @current_row_writer&.forget_column_style_ids
      @time_like_style_ids.clear
      @has_named_cell_styles = true
      nil
    end

    # Sets or configures the workbook-wide default font.
    #
    # @param name [String, Hash, nil] Font name or font options Hash.
    # @param size [Float, Integer, nil] Font size in points.
    # @param opts [Hash] Additional font options (e.g. `bold:`, `italic:`, `family:`, `charset:`, `color:`).
    # @return [void]
    # @api public
    #: (?String | Hash[Symbol, untyped]? name, ?Float | Integer | nil size, **untyped opts) -> void
    def default_font(name = nil, size = nil, **opts)
      font_opts = name.is_a?(Hash) ? name.merge(opts) : opts
      unless font_opts.empty?
        validated = DslHelpers.validate_allowed_keywords(font_opts, allowed: DslHelpers::DEFAULT_FONT_KEYS, context: "default_font")
        DslHelpers.validate_font_fill_enums!(validated)
      end
      @style_writer.default_font(name, size, **opts)
    end

    # Proxy object yielded by the `sheet` method to prevent writing to inactive sheets in streaming mode.
    #
    # The settings that are written at the start of a sheet are given before its first row:
    # `column`, `group_columns`, `freeze_pane`, `split_pane`, `selection`, `sheet_view`,
    # `sheet_format`, `sheet_properties`, `outline_properties`, `tab_color=`, `code_name=`,
    # `fit_to_page=`, and `page_setup` with `fit_to_width` or `fit_to_height`. After a row
    # is written or skipped they raise {Xlsxrb::Error}.
    #
    # @api public
    class WorksheetProxy
      # @param writer [StreamWriter]
      # @param sheet_name [String]
      def initialize(writer, sheet_name)
        @writer = writer
        @sheet_name = sheet_name
      end

      # Returns the worksheet name.
      #
      # @return [String]
      # @api public
      #: () -> String
      def name
        @sheet_name
      end

      # Defines or configures a named cell style on the active sheet.
      #
      # @example
      #   s.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF")
      #
      # @param name [String, Symbol] The name of the style.
      # @param opts [Hash] Style options (e.g. bold: true, fill_color: "FF0000").
      # @yield [style_builder]
      # @yieldparam style_builder [Xlsxrb::StyleBuilder]
      # @return [nil] Configure the style with options or in the block.
      # @api public
      #: (String | Symbol name, **untyped opts) ?{ (Xlsxrb::StyleBuilder) -> void } -> nil
      def style(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.style(...)
      end

      # Merges a range of cells into a single cell.
      #
      # @example Merge with cell reference string
      #   s.merge("A1:C1")
      #
      # @param range [String] The cell range (e.g. "A1:B2").
      # @return [void]
      # @api public
      #: (String range) -> void
      def merge(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_merge, ...)
      end

      # Adds a drawing shape to the sheet.
      #
      # @example
      #   s.shape(preset: :ellipse, text: "Circle", from_column: 1, from_row: 1, to_column: 4, to_row: 5)
      #
      # @param preset [Symbol] Preset shape type (e.g. :rect, :ellipse).
      # @param text [String, nil] Shape label text.
      # @param from_column [Integer, nil] Starting column index (0-based).
      # @param from_row [Integer] Starting row index (0-based).
      # @param to_column [Integer, nil] Ending column index (0-based).
      # @param to_row [Integer] Ending row index (0-based).
      # @param opts [Hash] Additional shape formatting options.
      # @return [void]
      # @api public
      #: (?preset: Symbol, ?text: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer, **untyped opts) -> void
      def shape(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_shape, ...)
      end

      # Appends a row of cells to the active sheet.
      #
      # @example Write an array of values
      #   s.row(["Name", "Age", "City"])
      #
      # @example Write with explicit column keys and styles
      #   s.row({ A: "Header", C: 100 }, cell_styles: { A: :bold })
      #
      # @param values [Array, Hash] The cell values (e.g. `[1, 2, 3]` or `{ A: 1, C: 3 }`).
      # @param cell_styles [String, Symbol, Array, Hash, nil] Style names or hashes to apply to cells.
      # @param row_style [Integer, Symbol, String, Hash, nil] Row style format or index.
      # @param height [Float, Integer, nil] The row height in points (0 - 409).
      # @param hidden [Boolean] Whether the row is hidden.
      # @param custom_height [Boolean] Whether to flag as custom height.
      # @param outline_level [Integer, nil] Grouping/outline level (0 - 7).
      # @param collapsed [Boolean] Whether the row is collapsed.
      # @return [void]
      # @api public
      #: (Array[untyped] | Hash[untyped, untyped] values, ?cell_styles: untyped, ?row_style: untyped, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool, ?collapsed: bool, ?outline_level: Integer | nil) -> void
      def row(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_row, values, cell_styles, row_style, height, hidden, custom_height, collapsed, outline_level)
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
      #   s.skip_rows(3)
      #
      # @param count [Integer] Number of rows to skip (must be >= 1).
      # @return [void]
      # @api public
      #: (?Integer count) -> void
      def skip_rows(count = 1)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_skip_rows, count)
      end

      # Configures column width and properties.
      #
      # @example Set column A width
      #   s.column(0, width: 25.0)
      #
      # @param index [Integer, String, Symbol, Range, Array] 0-based column index, letter ("A", :A), range, or array.
      # @param width [Float, Integer, nil] Column width in characters.
      # @param hidden [Boolean] Whether the column is hidden.
      # @param custom_width [Boolean] Whether to flag as custom width.
      # @param outline_level [Integer, nil] Grouping/outline level (0 - 7).
      # @param collapsed [Boolean] Whether the outline group is collapsed.
      # @param style [Integer, Symbol, String, Hash, nil] Column style format or index.
      # @param best_fit [Boolean] Whether the column automatically fits content.
      # @return [void]
      # @api public
      #: (Integer | String | Symbol | Range[Integer | String | Symbol] | Array[Integer | String | Symbol] index, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool, ?outline_level: Integer | nil, ?collapsed: bool, ?style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?best_fit: bool) -> void
      def column(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_column, ...)
      end

      # Groups multiple columns together with outline hierarchy.
      #
      # @param index [Integer, String, Range, Array] Column index, letter, range, or array.
      # @param level [Integer] Grouping outline level (1 to 7).
      # @param collapsed [Boolean] Whether the group is collapsed.
      # @param hidden [Boolean] Whether the columns are hidden.
      # @param width [Float, Integer, nil] Optional column width.
      # @param style [Integer, Symbol, String, nil] Optional column style.
      # @return [void]
      # @api public
      #: (Integer | String | Range[Integer | String] | Array[Integer | String] index, ?level: Integer, ?collapsed: bool, ?hidden: bool, ?width: Float | Integer | nil, ?style: untyped) -> void
      def group_columns(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_group_columns, ...)
      end

      # Groups the rows written inside the block under an outline level.
      #
      # A stream writer groups rows as it writes them, so the block is required:
      # rows that are already written cannot be grouped.
      #
      # @example Group two rows
      #   s.group_rows(level: 1, collapsed: true) do
      #     s.row(["Detail 1"])
      #     s.row(["Detail 2"])
      #   end
      #
      # @param rows [Range, Array, Integer, nil] Unused in streaming write.
      # @param level [Integer] Grouping outline level (1 to 7).
      # @param collapsed [Boolean] Whether the group is collapsed.
      # @param hidden [Boolean] Whether the rows are hidden.
      # @yield The block that writes the rows of the group.
      # @return [void]
      # @raise [ArgumentError] If no block is given.
      # @api public
      #: (?untyped rows, ?level: Integer, ?collapsed: bool, ?hidden: bool) { (self) -> void } -> void
      def group_rows(rows = nil, level: 1, collapsed: false, hidden: false)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        if block_given?
          @writer.__send__(:_sheet_group_rows, rows, level: level, collapsed: collapsed, hidden: hidden) do
            yield self
          end
        else
          @writer.__send__(:_sheet_group_rows, rows, level: level, collapsed: collapsed, hidden: hidden)
        end
      end

      # Configures or queries worksheet-level outline and grouping view properties.
      #
      # @param summary_below [Boolean, nil] Summary rows below detail rows.
      # @param summary_right [Boolean, nil] Summary columns to the right of detail columns.
      # @param show_outline_symbols [Boolean, nil] Outline symbols visible.
      # @param apply_styles [Boolean, nil] Automatic styles applied.
      # @param opts [Hash] Additional options.
      # @return [Hash<Symbol, untyped>, void]
      # @api public
      #: () -> Hash[Symbol, untyped]
      #: (?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?, ?apply_styles: bool?, **untyped opts) -> void
      def outline_properties(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_outline_properties, ...)
      end

      # Sets worksheet-level outline and grouping view properties.
      #
      # @param opts [Hash] Outline properties.
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] opts) -> void
      def outline_properties=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_outline_properties=, opts)
      end

      # Adds a chart to the active sheet.
      #
      # @example
      #   s.chart(:bar) do |chart_builder|
      #     chart_builder.title = "Quarterly Sales"
      #     chart_builder.series(values: "Sheet1!$B$2:$B$5", categories: "Sheet1!$A$2:$A$5", name: "Revenue")
      #   end
      #
      # @param type [Symbol, String, nil] The chart type (:bar, :col, :line, :pie, :scatter, :area, :doughnut, :radar).
      # @param options [Hash] Additional chart options.
      # @yield [chart_builder]
      # @yieldparam chart_builder [Xlsxrb::ChartBuilder]
      # @return [void]
      # @api public
      #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> void
      def chart(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_chart, ...)
      end

      # Adds a hyperlink to a cell.
      #
      # @example Positional URL
      #   s.hyperlink("A1", "https://example.com", display: "Example")
      #
      # @example Keyword location
      #   s.hyperlink("A1", location: "https://example.com", tooltip: "Go to Example")
      #
      # @param cell [String] The cell reference (e.g. "A1").
      # @param url [String, nil] The target URL or URI.
      # @param display [String, nil] Display text for the link.
      # @param tooltip [String, nil] Tooltip text when hovering.
      # @param location [String, nil] Destination location / URL (keyword alternative).
      # @return [void]
      # @api public
      #: (String cell, ?(String | Elements::Hyperlink)? url, ?display: String?, ?tooltip: String?, ?location: String?) -> void
      def hyperlink(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_hyperlink, ...)
      end

      # Returns the auto-filter range on the active sheet, or nil if none.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def auto_filter
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_auto_filter)
      end

      # Sets the auto-filter range on the active sheet.
      #
      # @param range [String, nil] The cell range (e.g. "A1:D10").
      # @return [String, nil]
      # @api public
      #: (String? range) -> String?
      def auto_filter=(range)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_auto_filter=, range)
      end

      # Sets filter criteria for a column in the auto-filter.
      #
      # @example Simple values filter
      #   s.filter_column(0, ["Active", "Pending"])
      #
      # @param col_id [Integer, String, Symbol] 0-based column index relative to auto-filter range or column letter.
      # @param filter [Hash] Values or filter specification hash.
      # @return [void]
      # @api public
      #: (Integer | String | Symbol col_id, (Hash[untyped, untyped] | Array[untyped]) filter) -> void
      def filter_column(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_filter_column, ...)
      end

      # Configures or queries sort state on a range.
      #
      # When called with no arguments, returns the {Elements::SortState} value object.
      # When called with arguments, updates sort state and returns nil.
      #
      # @param ref [String, nil] The range to sort.
      # @param sort_conditions [Array<Hash>, nil] Sort conditions array.
      # @param opts [Hash] Additional sort options.
      # @return [Elements::SortState, nil, void]
      # @api public
      #: () -> Elements::SortState?
      #: (?String? ref, ?Array[Hash[untyped, untyped]]? sort_conditions, **untyped opts) -> void
      def sort_state(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sort_state, ...)
      end

      # Sets sort state configuration for the active sheet.
      #
      # @param opts [Elements::SortState, Hash, nil] Sort state options.
      # @return [void]
      # @api public
      #: (Elements::SortState | Hash[Symbol, untyped] | nil opts) -> void
      def sort_state=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sort_state=, opts)
      end

      # Adds data validation rules to a range.
      #
      # @example Dropdown list validation
      #   s.data_validation("B2:B100", type: :list, formula1: '"High,Medium,Low"')
      #
      # @example Block syntax
      #   s.data_validation("B2:B100") do |dv|
      #     dv.type = :list
      #     dv.formula1 = '"High,Medium,Low"'
      #   end
      #
      # @param range [String, nil] The cell range (e.g. "B2:B10").
      # @param type [Symbol, nil] Validation type (:list, :whole, :decimal, :date, :time, :text_length, :custom).
      # @param opts [Hash] Validation options.
      # @yield [data_validation_builder] Optional configuration block.
      # @return [void]
      # @api public
      #: (?String? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> void
      def data_validation(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_data_validation, ...)
      end

      # Adds conditional formatting to a range.
      #
      # @example Highlight values greater than 100
      #   s.conditional_format("A1:A10", type: :cell_is, operator: :greater_than, formula: 100, fill_color: "FFDBEAFE", bold: true)
      #
      # @example Hierarchical differential format (dxf)
      #   s.conditional_format("B2:B20", type: :cell_is, operator: :equal, formula: "0",
      #                        dxf: { font: { bold: false, color: { auto: true } }, fill: { pattern: :none, bg_color: "FFFF00" } })
      #
      # @param sqref [String, nil] The cell range (e.g. "A1:A10").
      # @param type [Symbol, nil] Rule type (:cell_is, :color_scale, :data_bar, :expression).
      # @param opts [Hash] Rule options.
      # @option opts [Hash] :dxf Hierarchical differential format specification.
      # @option opts [Integer] :format_id Pre-registered differential format index (dxfId).
      # @yield [conditional_format_builder] Optional block for configuration.
      # @return [void]
      # @api public
      #: (?String? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> void
      def conditional_format(sqref = nil, **opts, &)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_conditional_format, sqref, **opts, &)
      end

      # Adds a formatted Excel Table to the sheet.
      #
      # @example Standard keyword arguments
      #   s.table("A1:C10", columns: ["ID", "Name", "Total"], name: "SalesTable", style: "TableStyleMedium9")
      #
      # @example Block syntax
      #   s.table("A1:C10") do |t|
      #     t.columns = ["ID", "Name", "Total"]
      #     t.style = "TableStyleMedium9"
      #   end
      #
      # @param ref [String, nil] The cell range for the table (e.g. "A1:D10").
      # @param columns [Array<String>, Array<Hash>, nil] Column names or definitions.
      # @param name [String, nil] Table name.
      # @param display_name [String, nil] Display name.
      # @param style [String, nil] Table style name.
      # @param opts [Hash] Additional options.
      # @yield [table_builder] Optional configuration block.
      # @return [void]
      # @api public
      #: (?String? ref, ?columns: untyped, ?name: String?, ?display_name: String?, ?style: String?, **untyped opts) ?{ (TableBuilder) -> void } -> void
      def table(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_table, ...)
      end

      # Adds a comment to a cell.
      #
      # @example
      #   s.comment("A1", "Reviewed and approved", author: "Auditor")
      #
      # @param cell [String] The cell reference (e.g. "A1").
      # @param text [String] The comment text.
      # @param author [String] The author name.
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
      def comment(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_comment, ...)
      end

      # Adds a threaded comment to a cell.
      #
      # @param cell [String] The cell reference (e.g. "A1").
      # @param text [String] The comment text.
      # @param author [String] The author name.
      # @param created_at [String, Time, nil] Optional ISO 8601 timestamp.
      # @param id [String, nil] Optional GUID for this comment.
      # @param parent_id [String, nil] Optional parent comment GUID for replies.
      # @param resolved [Boolean, nil] Optional resolved flag.
      # @param author_id [String, nil] Optional author/user ID.
      # @param provider_id [String, nil] Optional provider ID.
      # @return [void]
      # @api public
      #: (String cell, String text, ?author: untyped, ?created_at: untyped, ?id: String?, ?parent_id: String?, ?resolved: bool?, ?author_id: String?, ?provider_id: String?) -> void
      def threaded_comment(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_threaded_comment, ...)
      end

      # Adds a Pivot Table to the sheet.
      #
      # @param source_ref [String] Source data range reference (e.g. "Sheet1!A1:D100").
      # @param row_fields [Array<String>] Field names for rows.
      # @param data_fields [Array<String>] Field names for data values.
      # @param column_fields [Array<String>, nil] Field names for columns.
      # @param ref [String, nil] Target top-left cell reference (default: "E1").
      # @param name [String, nil] Pivot table name.
      # @param field_names [Array<String>, nil] Override field names.
      # @param items [Hash{Integer => Array}, nil] Items of each field, by 0-based field index.
      # @param opts [Hash] Additional options.
      # @return [void]
      # @api public
      #: (String source_ref, row_fields: untyped, data_fields: untyped, ?column_fields: untyped, ?ref: String?, ?name: String?, ?field_names: untyped, ?items: untyped, **untyped opts) -> void
      def pivot_table(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_pivot_table, ...)
      end

      # Adds sparklines to the sheet.
      #
      # @example
      #   s.sparkline_group(sparklines: [{ data_ref: "A1:E1", location_ref: "F1" }], type: :line)
      #
      # @param sparklines [Array<Hash>] Array of { data_ref:, location_ref: } hashes.
      # @param type [Symbol, nil] :line (default), :column, or :stacked.
      # @param opts [Hash] Additional sparkline options.
      # @return [void]
      # @api public
      #: (sparklines: Array[Hash[Symbol, untyped]], ?type: Symbol?, **untyped opts) -> void
      def sparkline_group(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sparkline_group, ...)
      end

      # Sets workbook-level properties.
      #
      # Gets the sheet visibility state (:visible, :hidden, or :very_hidden).
      #
      # @return [Symbol]
      # @api public
      #: () -> Symbol
      def state
        @writer.__send__(:_sheet_state)
      end

      # Sets the sheet visibility state (:visible, :hidden, or :very_hidden).
      #
      # @param new_state [Symbol] The new state.
      # @return [Symbol]
      # @api public
      #: (Symbol new_state) -> Symbol
      def state=(new_state)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_state=, new_state)
        @writer.__send__(:_sheet_state)
      end

      # Gets the tab color of this worksheet.
      #
      # @return [Elements::Color, nil]
      # @api public
      #: () -> Elements::Color?
      def tab_color
        @writer.__send__(:_sheet_tab_color)
      end

      # Sets the tab color of this worksheet.
      #
      # @param spec [Elements::Color, String, Symbol, Hash, nil] Tab color specification.
      # @return [Elements::Color, nil]
      # @api public
      #: (Elements::Color | String | Symbol | Hash[Symbol, untyped] | nil spec) -> Elements::Color?
      def tab_color=(spec)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_tab_color=, spec)
      end

      # Configures or queries sheet properties.
      #
      # @param opts [Hash] Keyword options for sheet properties.
      # @return [Elements::SheetProperties, void]
      # @api public
      #: () -> Elements::SheetProperties
      #: (**untyped opts) -> void
      def sheet_properties(**opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_properties, **opts)
      end

      # Replaces worksheet properties.
      # @param opts [Hash, Elements::SheetProperties]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::SheetProperties opts) -> void
      def sheet_properties=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_properties=, opts)
      end

      # Adds a defined name (named range or formula) scoped to this sheet or workbook.
      # Bare cell references and coordinate keywords are automatically formatted with sheet quotes and absolute $ references.
      #
      # @param name [String] Defined name identifier.
      # @param value [Object, nil] Value or formula expression.
      # @param hidden [Boolean] Whether the defined name is hidden.
      # @param columns [Integer, String, nil] Column index or letter for coordinate-based reference.
      # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference.
      # @param range [String, nil] Cell range reference.
      # @param sheet [String, nil] Reference sheet name (defaults to current sheet).
      # @param scope [String, Symbol, nil] Scope identifier (:workbook or sheet name).
      # @return [void]
      # @api public
      #: (String name, ?untyped value, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?sheet: String?, ?scope: (String | Symbol)?) -> void
      def defined_name(name, value = nil, hidden: false, columns: nil, rows: nil, range: nil, sheet: nil, scope: nil)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        local_sheet = DslHelpers.resolve_defined_name_scope(scope, current_sheet: @sheet_name)
        ref_sheet = sheet || @sheet_name
        @writer.defined_name(name, value, sheet: ref_sheet, scope: local_sheet, hidden: hidden, columns: columns, rows: rows, range: range)
      end

      # Configures or queries freeze panes (<pane state="frozen">).
      #
      # When called with no arguments, returns the {Elements::FreezePane} value object or nil.
      # When called with arguments, configures the freeze pane and returns nil.
      #
      # @example Freeze top row
      #   s.freeze_pane(row: 1)
      #
      # @example Freeze first column and top 2 rows
      #   s.freeze_pane(row: 2, column: 1)
      #
      # @param row [Integer, nil] Number of rows to freeze.
      # @param column [Integer, String, nil] Number of columns to freeze.
      # @return [Elements::FreezePane, nil, void]
      # @api public
      #: () -> Elements::FreezePane?
      #: (?row: Integer | nil, ?column: (Integer | String)?, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
      def freeze_pane(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_freeze_pane, ...)
      end

      # Sets or clears freeze pane configuration.
      #
      # @param opts [Elements::FreezePane, Hash, nil] Freeze pane options.
      # @return [void]
      # @api public
      #: (Elements::FreezePane | Hash[Symbol, untyped] | nil opts) -> void
      def freeze_pane=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_freeze_pane=, opts)
      end

      # Returns the print area range for this worksheet, or nil if none.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def print_area
        @writer.__send__(:_sheet_print_area, sheet: @sheet_name)
      end

      # Sets the print area for this worksheet.
      #
      # @param range [String, nil] Cell range (e.g. "A1:G50").
      # @return [String, nil]
      # @api public
      #: (String? range) -> String?
      def print_area=(range)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:set_print_area, range, sheet: @sheet_name)
      end

      # Sets or gets repeating print titles (rows and/or columns) for pagination.
      #
      # When called with no arguments, returns the {Elements::PrintTitles} value object or nil.
      # When called with arguments, updates print titles and returns nil.
      #
      # @param rows [String, Integer, Range, nil] Repeating row range (e.g. "1:2").
      # @param columns [String, Integer, Symbol, Range, nil] Repeating column range (e.g. "A:B").
      # @return [Elements::PrintTitles, nil, void]
      # @api public
      #: () -> Elements::PrintTitles?
      #: (?rows: (String | Integer | Range[Integer])?, ?columns: (String | Integer | Symbol | Range[untyped])?) -> void
      def print_titles(rows: nil, columns: nil)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        if rows.nil? && columns.nil?
          @writer.__send__(:_sheet_print_titles, sheet: @sheet_name)
        else
          @writer.__send__(:_sheet_print_titles, rows: rows, columns: columns, sheet: @sheet_name)
        end
      end

      # Sets repeating print titles for this worksheet.
      #
      # @param opts [Elements::PrintTitles, Hash, nil] Options with :rows and/or :columns.
      # @return [Elements::PrintTitles, Hash, nil]
      # @api public
      #: (Elements::PrintTitles | Hash[Symbol, untyped] | nil opts) -> (Elements::PrintTitles | Hash[Symbol, untyped] | nil)
      def print_titles=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        if opts.nil?
          @writer.__send__(:_sheet_clear_print_titles, sheet: @sheet_name)
        else
          @writer.__send__(:_sheet_print_titles, **opts.to_h, sheet: @sheet_name)
        end
        opts
      end
      # simplecov:enable

      # Splits sheet view into panes or queries split pane settings (<pane>).
      #
      # When called with no arguments, returns the {Elements::SplitPane} value object or nil.
      # When called with arguments, configures the split pane and returns nil.
      #
      # @param x_split [Integer, nil] Horizontal split position.
      # @param y_split [Integer, nil] Vertical split position.
      # @param top_left_cell [String, nil] Top-left visible cell in bottom-right pane.
      # @param active_pane [String, Symbol, nil] Active pane identifier.
      # @param state [String, Symbol, nil] Split state.
      # @return [Elements::SplitPane, nil, void]
      # @api public
      #: () -> Elements::SplitPane?
      #: (?x_split: Integer | nil, ?y_split: Integer | nil, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
      def split_pane(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_split_pane, ...)
      end

      # Sets or clears split pane configuration.
      #
      # @param opts [Elements::SplitPane, Hash, nil] Split pane options.
      # @return [void]
      # @api public
      #: (Elements::SplitPane | Hash[Symbol, untyped] | nil opts) -> void
      def split_pane=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_split_pane=, opts)
      end

      # Sets or queries the active/selected cell on the sheet (<selection>).
      #
      # When called with no arguments, returns the selection ({Elements::Selection}, Array, or nil).
      # When called with arguments, updates the selection and returns nil.
      #
      # @param active_cell [String, nil] Cell reference (e.g. "A1") or range (e.g. "A1:D10").
      # @param sqref [String, nil] Selection range.
      # @param pane [Symbol, nil] Pane identifier.
      # @return [Elements::Selection, Array<Elements::Selection>, nil, void]
      # @api public
      #: () -> (Elements::Selection | Array[Elements::Selection])?
      #: (?String? active_cell, ?sqref: String?, ?pane: Symbol?) -> void
      def selection(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_selection, ...)
      end

      # Sets or clears the selection configuration.
      #
      # @param opts [Elements::Selection, Array<Elements::Selection, Hash>, Hash, nil]
      # @return [void]
      # @api public
      #: (Elements::Selection | Array[Elements::Selection | Hash[Symbol, untyped]] | Hash[Symbol, untyped] | nil opts) -> void
      def selection=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_selection=, opts)
      end

      # Configures or queries page margins for printing (<pageMargins>).
      #
      # When called with no arguments, returns the {Elements::PageMargins} value object or nil.
      # When called with arguments, configures page margins and returns nil.
      #
      # @param left [Float, nil] Left margin in inches.
      # @param right [Float, nil] Right margin in inches.
      # @param top [Float, nil] Top margin in inches.
      # @param bottom [Float, nil] Bottom margin in inches.
      # @param header [Float, nil] Header margin in inches.
      # @param footer [Float, nil] Footer margin in inches.
      # @return [Elements::PageMargins, nil, void]
      # @api public
      #: () -> Elements::PageMargins?
      #: (?left: Float | nil, ?right: Float | nil, ?top: Float | nil, ?bottom: Float | nil, ?header: Float | nil, ?footer: Float | nil) -> void
      def page_margins(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_page_margins, ...)
      end

      # Sets or clears page margins configuration.
      #
      # @param opts [Hash, Elements::PageMargins, nil]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::PageMargins | nil opts) -> void
      def page_margins=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_page_margins=, opts)
      end

      # Configures or queries page orientation, paper size, and print setup (<pageSetup>).
      #
      # When called with no arguments, returns the {Elements::PageSetup} value object.
      # When called with keyword arguments, updates page setup and returns nil.
      #
      # @param orientation [String, Symbol, nil] "portrait" or "landscape" (or :portrait, :landscape).
      # @param paper_size [Integer, nil] Paper size index (e.g. 9 for A4, 1 for Letter).
      # @param opts [Hash] Additional options (scale, fit_to_width, fit_to_height).
      # @return [Elements::PageSetup, void]
      # @api public
      #: () -> Elements::PageSetup
      #: (**untyped opts) -> void
      def page_setup(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_page_setup, ...)
      end

      # Sets page setup configuration.
      #
      # @param opts [Hash, Elements::PageSetup]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::PageSetup opts) -> void
      def page_setup=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_page_setup=, opts)
      end

      # Configures or queries header and footer text for printing (<headerFooter>).
      #
      # When called with no arguments, returns the {Elements::HeaderFooter} value object.
      # When called with keyword arguments, updates headers and footers and returns nil.
      #
      # @param opts [Hash] Header and footer specifications.
      # @return [Elements::HeaderFooter, void]
      # @api public
      #: () -> Elements::HeaderFooter
      #: (**untyped opts) -> void
      def header_footer(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_header_footer, ...)
      end

      # Sets header and footer configuration.
      #
      # @param opts [Hash, Elements::HeaderFooter]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::HeaderFooter opts) -> void
      def header_footer=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_header_footer=, opts)
      end

      # Configures or gets print options (e.g. gridlines, headings).
      # Configures or queries print options.
      #
      # @param opts [Hash] Additional options.
      # @return [Elements::PrintOptions, void]
      # @api public
      #: () -> Elements::PrintOptions
      #: (**untyped opts) -> void
      def print_options(**opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_print_options, **opts)
      end

      # Replaces print options.
      # @param opts [Hash, Elements::PrintOptions]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::PrintOptions opts) -> void
      def print_options=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_print_options=, opts)
      end

      # Sets or queries sheet-level protection with optional password hashing (<sheetProtection>).
      #
      # When called with no arguments, returns the {Elements::SheetProtection} value object or nil.
      # When called with keyword arguments, sets sheet protection and returns nil.
      #
      # @param opts [Hash] Protection options.
      # @return [Elements::SheetProtection, nil, void]
      # @api public
      #: () -> Elements::SheetProtection?
      #: (**untyped opts) -> void
      def sheet_protection(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_protection, ...)
      end

      # Sets or clears sheet protection configuration.
      #
      # @param opts [Elements::SheetProtection, Hash, Boolean, nil]
      # @return [void]
      # @api public
      #: (Elements::SheetProtection | Hash[Symbol, untyped] | bool | nil opts) -> void
      def sheet_protection=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_protection=, opts)
      end

      # Returns column configurations defined for this worksheet.
      #
      # @return [Array<Elements::Column>]
      # @api public
      #: () -> Array[Elements::Column]
      def columns
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_columns)
      end

      # Inserts an image into the sheet.
      #
      # @param file_data [String] Binary image data or file content.
      # @param ext [String, Symbol, nil] Optional expected image extension; auto-detected from bytes when nil.
      # @param from_column [Integer, nil] Starting column index (0-based).
      # @param from_row [Integer] Starting row index (0-based).
      # @param to_column [Integer, nil] Ending column index (0-based).
      # @param to_row [Integer] Ending row index (0-based).
      # @param opts [Hash] Additional anchor and sizing options.
      # @return [void]
      # @api public
      #: (String | Pathname | IO | StringIO file_data, ?extension: (String | Symbol)?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer, **untyped opts) -> void
      def image(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_image, ...)
      end

      # Gets the worksheet background image (<picture>).
      #
      # @return [Elements::BackgroundImage, nil]
      # @api public
      #: () -> Elements::BackgroundImage?
      def background_image
        @writer.__send__(:_sheet_background_image)
      end

      # Sets the worksheet background image (<picture>).
      #
      # @param val [String, Pathname, IO, StringIO, Hash, Elements::Image, nil] Image data, or a Hash with +:data+ and
      #   optional +:extension+. A String is always the image itself: to use a file, pass a +Pathname+ or +File.binread(path)+.
      # @return [untyped]
      # @api public
      #: (untyped val) -> untyped
      def background_image=(val)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_background_image=, val)
      end

      # Embeds an image into a print header or footer slot (<legacyDrawingHF>).
      #
      # Excel renders the embedded image wherever `&G` appears in the matching `header_footer`
      # field. As required by ADR 0012, `data` as a String is always raw binary image bytes and is never read as a path.
      #
      # @param data [String, Pathname, IO, StringIO] Raw binary image bytes, Pathname, or readable IO.
      # @param position [Symbol] Target header/footer slot (`:left_header`, `:center_header`, etc.).
      # @param extension [String, Symbol, nil] Optional expected image format extension; auto-detected from bytes when nil.
      # @return [void]
      # @api public
      #: (String | Pathname | IO | StringIO data, ?position: Symbol, ?extension: (String | Symbol)?) -> void
      def header_footer_image(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_header_footer_image, ...)
      end

      # Configures or gets sheet view settings (zoom scale, grid lines visibility).
      #
      # @param opts [Hash] Additional options.
      # @return [Elements::SheetView, void]
      # @api public
      #: () -> Elements::SheetView
      #: (**untyped opts) -> void
      def sheet_view(**opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_view, **opts)
      end

      # Replaces sheet view properties.
      # @param opts [Hash, Elements::SheetView]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::SheetView opts) -> void
      def sheet_view=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_view=, opts)
      end

      # Configures or gets sheet format properties (e.g. default_row_height, default_column_width).
      #
      # @param opts [Hash] Keyword arguments for sheet format properties.
      # @return [Elements::SheetFormat, void]
      # @api public
      #: () -> Elements::SheetFormat
      #: (**untyped opts) -> void
      def sheet_format(**opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_format, **opts)
      end

      # Replaces sheet format properties.
      # @param opts [Hash, Elements::SheetFormat]
      # @return [void]
      # @api public
      #: (Hash[Symbol, untyped] | Elements::SheetFormat opts) -> void
      def sheet_format=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_format=, opts)
      end

      # simplecov:disable
      # Edge case / untested delegation block
      # Adds a horizontal page break after the given row index.
      #
      # @param row_index [Integer] 0-based row index.
      # @return [void]
      # @api public
      #: (Integer row_index) -> void
      def row_break(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_row_break, ...)
      end
      # simplecov:enable

      # simplecov:disable
      # Edge case / untested delegation block
      # Adds a vertical page break after the given column.
      #
      # @param col [Integer, String, Symbol] 0-based column index or column letter.
      # @return [void]
      # @api public
      #: (Integer | String | Symbol col) -> void
      def column_break(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_column_break, ...)
      end
      # simplecov:enable

      # Adds a protected range to the sheet.
      #
      # @param name [String] Name of the protected range.
      # @param sqref [String] Cell range (e.g. "A1:B10").
      # @param password [String, nil] Optional password or hash.
      # @param opts [Hash] Additional options.
      # @return [void]
      # @api public
      #: (String name, String sqref, ?password: String?, **untyped opts) -> void
      def protected_range(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_protected_range, ...)
      end

      # Adds a cell watch to the sheet.
      #
      # @param ref [String] Cell reference (e.g. "A1").
      # @return [void]
      # @api public
      #: (String ref) -> void
      def cell_watch(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_cell_watch, ...)
      end

      # Adds an ignored error entry to the sheet.
      #
      # @param sqref [String] Cell range reference (e.g. "A1" or "A1:B10").
      # @param opts [Hash] Error check flags to ignore.
      # @return [void]
      # @api public
      #: (String sqref, ?eval_error: bool, ?two_digit_text_year: bool, ?number_stored_as_text: bool, ?formula: bool, ?formula_range: bool, ?unlocked_formula: bool, ?empty_cell_reference: bool, ?list_data_validation: bool, ?calculated_column: bool) -> void
      def ignored_error(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_ignored_error, ...)
      end

      # Returns the ignored error entries configured for this sheet.
      #
      # @return [Array<Elements::IgnoredError>]
      # @api public
      #: () -> Array[Elements::IgnoredError]
      def ignored_errors
        @writer.__send__(:_sheet_ignored_errors)
      end

      # Gets phonetic (furigana) guide properties for the sheet.
      #
      # @return [Elements::PhoneticProperties, nil]
      # @api public
      #: () -> Elements::PhoneticProperties?
      def phonetic_properties
        @writer.__send__(:_sheet_phonetic_properties)
      end

      # Sets phonetic (furigana) guide properties for the sheet.
      #
      # @param spec [Hash, Integer, nil] Options hash or font ID integer.
      # @return [Hash[Symbol, untyped], Integer, nil]
      # @api public
      #: (Hash[Symbol, untyped] | Integer | nil spec) -> (Hash[Symbol, untyped] | Integer | nil)
      def phonetic_properties=(spec)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_phonetic_properties=, spec)
      end

      # Gets the internal code name of the worksheet.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def code_name
        @writer.code_name
      end

      # Sets the internal code name of the worksheet.
      #
      # @param val [String, Symbol, nil] The code name.
      # @return [String, nil]
      # @api public
      #: (String | Symbol | nil val) -> String?
      def code_name=(val)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.code_name = val
      end

      # Returns whether page setup fits content to page width/height.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def fit_to_page?
        @writer.__send__(:_sheet_fit_to_page?)
      end

      # Sets whether page setup fits content to page width/height.
      #
      # @param enabled [Boolean, nil] Whether to fit to page.
      # @return [Boolean]
      # @api public
      #: (bool? enabled) -> bool??
      def fit_to_page=(enabled)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_fit_to_page=, enabled)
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
        if opts.empty?
          @writer.__send__(:_sheet_sheet_calc_properties)
        else
          raise inactive_sheet_error if @writer.current_sheet != @sheet_name

          @writer.__send__(:_sheet_sheet_calc_properties, **opts)
        end
      end

      # Sets worksheet calculation properties (<sheetCalcPr>).
      #
      # @param spec [Hash, Elements::SheetCalcProperties, nil] Calculation properties hash or value object.
      # @return [Hash, Elements::SheetCalcProperties, nil]
      # @api public
      #: ((Hash[Symbol, untyped] | Elements::SheetCalcProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalcProperties | nil)
      def sheet_calc_properties=(spec)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_calc_properties=, spec)
      end

      private

      # The error for writing through a proxy whose sheet is not the current sheet: an
      # earlier sheet, or a sheet that was never created.
      #: () -> Error
      def inactive_sheet_error
        return Error.new("Sheet '#{@sheet_name}' does not exist. Create it with sheet before writing to it.") unless @writer.sheet_names.include?(@sheet_name)

        Error.new("Sheet '#{@sheet_name}' is no longer active. In streaming mode, you cannot write to a previous sheet.")
      end
    end

    # Returns the list of worksheet names created in this workbook so far.
    #
    # @return [Array<String>] Worksheet names.
    # @api public
    #: () -> Array[String]
    def sheet_names
      names = @sheets.map { |s| s.respond_to?(:name) ? s.name : s[:name].to_s }
      names << @current_sheet if @current_sheet
      names
    end

    # Adds a new sheet to the workbook, makes it the current sheet, and starts streaming
    # rows into it. Rows can be written to it until the next sheet is added.
    #
    # @param name [String, nil] Sheet name (max 31 characters).
    # @param state [Symbol, String, nil] Sheet visibility state (:visible, :hidden, :very_hidden).
    # @param tab_color [String, Hash, Symbol, nil] Tab color hex string (e.g. "FF0000") or hash options.
    # @param code_name [String, Symbol, nil] Internal VBA code name of the sheet.
    # @param opts [Hash] Sheet-level configuration.
    # @yield [sheet_proxy]
    # @yieldparam sheet_proxy [WorksheetProxy] The streaming sheet proxy.
    # @return [WorksheetProxy] The writer of the new sheet, the same object that {#[]}
    #   returns for it.
    # @api public
    #: (?String? name, ?state: Symbol?, ?tab_color: String | Hash[Symbol, untyped] | Symbol | nil, ?code_name: String | Symbol | nil, **untyped opts) ?{ (WorksheetProxy) -> void } -> WorksheetProxy
    def sheet(name = nil, state: nil, tab_color: nil, code_name: nil, **opts)
      check_open!
      sheet_count = @sheets.size + (@current_sheet ? 1 : 0)
      name ||= "Sheet#{sheet_count + 1}"
      raise ArgumentError, "Sheet name '#{name}' must be <= 31 characters, counted in UTF-16 code units as Excel does (Excel limitation)" if @strict_excel_mode && Ooxml::Utils.utf16_length(name) > 31
      raise ArgumentError, "Sheet name '#{name}' contains invalid characters (Excel limitation)" if name.match?(Elements::Worksheet.forbidden_name_chars)
      raise ArgumentError, "Sheet name '#{name}' cannot start or end with an apostrophe (Excel limitation)" if @strict_excel_mode && (name.start_with?("'") || name.end_with?("'"))
      raise ArgumentError, "Sheet name '#{name}' is reserved by Excel (Excel limitation)" if @strict_excel_mode && name.casecmp?("History")

      existing_names = @sheets.map { |s| DslHelpers.excel_name_key(s.respond_to?(:name) ? s.name : s[:name].to_s) }
      existing_names << DslHelpers.excel_name_key(@current_sheet) if @current_sheet
      raise ArgumentError, "Sheet name '#{name}' is already used. Excel requires unique sheet names." if @strict_excel_mode && existing_names.include?(DslHelpers.excel_name_key(name))

      active = opts.delete(:active)
      state = opts.delete(:state) if opts.key?(:state)
      hidden = opts.delete(:hidden)
      code_name = opts.delete(:code_name) if opts.key?(:code_name)
      tab_color = opts.delete(:tab_color) if opts.key?(:tab_color)
      state ||= :hidden if hidden
      state = Elements::Enums.normalize_input!(:sheet_state, state, name: :state) || :visible

      internal_sheet_setup(name, state: state)
      if active
        @active_sheet = name
        @workbook_view.delete(:active_sheet_index)
        @current_sheet_view[:tab_selected] = true
      end
      self._sheet_tab_color = tab_color if tab_color
      self.code_name = code_name if code_name
      _sheet_sheet_properties(**opts) unless opts.empty?

      proxy = @sheet_proxies[name] = WorksheetProxy.new(self, name)
      yield proxy if block_given?
      proxy
    end

    # Returns the {WorksheetProxy} of a sheet of this workbook. Without an argument, it
    # returns the writer of the current sheet, and adds a sheet when the workbook has none.
    # Only the current sheet can be written; the writer of an earlier sheet raises
    # {Xlsxrb::Error} when rows or settings are given to it.
    #
    # @param name_or_index [String, Symbol, Integer, nil] Sheet name or 0-based sheet index.
    # @yield [proxy]
    # @yieldparam proxy [WorksheetProxy]
    # @return [WorksheetProxy]
    # @raise [ArgumentError] If the workbook has no sheet with that name or at that index.
    # @api public
    #: (?String | Symbol | Integer | nil name_or_index) ?{ (WorksheetProxy) -> void } -> WorksheetProxy
    def [](name_or_index = nil)
      target_name = if name_or_index.nil?
                      @current_sheet || sheet.name
                    elsif name_or_index.is_a?(Integer)
                      all_names = sheet_names
                      all_names[name_or_index] || raise(ArgumentError, "Sheet index #{name_or_index} out of bounds")
                    else
                      name_or_index.to_s
                    end
      raise ArgumentError, "Sheet '#{target_name}' does not exist. Create it with sheet." unless sheet_names.include?(target_name)

      proxy = @sheet_proxies[target_name] || WorksheetProxy.new(self, target_name)
      yield proxy if block_given?
      proxy
    end

    # Internal: Start or switch to a named sheet (internal helper).
    # @api private
    #: (?String? name, ?state: Symbol) ?{ (WorksheetProxy) -> void } -> (WorksheetProxy | nil)
    def internal_sheet_setup(name = nil, state: :visible)
      flush_current_sheet
      name ||= "Sheet#{@sheets.size + 1}"
      @current_sheet = name
      @current_sheet_state = state
      @current_sheet_index = @sheets.size + 1
      @current_row_index = 0
      @sheet_entry_started = false
      @current_row_buffer = String.new(capacity: 65_536)
      @current_sheet_io = StringIO.new(@current_row_buffer)
      date1904 = @workbook_properties&.[](:date1904) ? true : false
      @current_row_writer = Ooxml::WorksheetWriter.new(@current_sheet_io, date1904: date1904)
      @current_row_writer.time_like_style_resolver = method(:time_like_style_id)
      @current_row_writer.strict_excel_mode = @strict_excel_mode
      @current_row_writer.instance_variable_set(:@started, true)

      @current_columns = []
      @current_column_style_names = {} # column index => style name, for date style variants
      @current_charts = []
      @current_hyperlinks = []
      @current_auto_filter = nil
      @current_filter_columns = {}
      @current_sort_state = nil
      @current_data_validations = []
      @current_conditional_formats = []
      @current_tables = []
      @current_pivot_tables = []
      @current_sparkline_groups = []
      @current_comments = []
      @current_threaded_comments = []
      @current_merge_cells = []
      @current_merge_index = DslHelpers::MergeRangeIndex.new
      @current_table_index = DslHelpers::MergeRangeIndex.new
      @current_freeze_pane = nil
      @current_split_pane = nil
      @current_selection = nil
      @current_page_margins = nil
      @current_page_setup = {}
      @current_header_footer = {}
      @current_print_options = {}
      @current_sheet_protection = nil
      @current_images = []
      @current_shapes = []
      @current_sheet_properties = {}
      @current_sheet_format = {}
      @current_sheet_view = {}
      @current_row_breaks = []
      @current_col_breaks = []
      @current_protected_ranges = []
      @current_cell_watches = []
      @current_ignored_errors = []
      @current_phonetic_properties = nil
      @current_sheet_calc_pr = nil
      @current_background_image = nil
      @current_header_footer_images = []
      @current_print_area = nil
      @current_print_titles = nil
      @current_row_outline_level = nil
      @current_row_collapsed = false
      @current_row_hidden = false
      @current_cells = {}

      return unless block_given?

      # simplecov:disable
      # Edge case / untested delegation block
      yield self
      flush_current_sheet
      # simplecov:enable
    end

    # @api private
    #: () -> void
    def start_sheet_entry
      return if @sheet_entry_started

      @sheet_entry_started = true
      @zip.start_entry("xl/worksheets/sheet#{@current_sheet_index}.xml")
      zip_io = Ooxml::WorkbookWriter::ZipEntryIO.new(@zip)

      row_buf = @current_row_writer.instance_variable_get(:@row_buffer)
      if row_buf && !row_buf.empty?
        @current_sheet_io.write(row_buf)
        row_buf.clear
      end

      if @current_columns && !@current_columns.empty? && @style_name_to_id
        @current_columns.each do |col|
          s = col[:style] || col[:style_index]
          if s.is_a?(Symbol) || s.is_a?(String)
            resolved = @style_name_to_id[s] || @style_name_to_id[s.to_s]
            col[:style] = resolved if resolved
          end
        end
      end

      date1904 = @workbook_properties&.[](:date1904) ? true : false
      @current_row_writer = Ooxml::WorksheetWriter.new(zip_io, date1904: date1904)
      @current_row_writer.time_like_style_resolver = method(:time_like_style_id)
      @current_row_writer.strict_excel_mode = @strict_excel_mode
      @current_row_writer.start(
        columns: @current_columns,
        sheet_properties: @current_sheet_properties.empty? ? nil : @current_sheet_properties,
        freeze_pane: @current_freeze_pane,
        split_pane: @current_split_pane,
        selection: @current_selection,
        sheet_view: @current_sheet_view.empty? ? nil : @current_sheet_view,
        sheet_format: @current_sheet_format.empty? ? nil : @current_sheet_format
      )
      @zip.write_data(@current_row_buffer) unless @current_row_buffer.empty?
      @current_row_buffer.clear
    end

    # Appends a row of values to the active sheet.
    #
    # @deprecated Call {#row} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param values [Array<Object>, Hash] The cell values.
    # @param cell_styles [String, Symbol, Array, Hash, nil] Style names or inline style definitions to apply to cells.
    # @param row_style [Integer, Symbol, String, Hash, nil] Row style format or index.
    # @param height [Float, Integer, nil] The row height in points (0 - 409).
    # @param hidden [Boolean] Whether the row is hidden.
    # @param custom_height [Boolean] Whether custom row height is set.
    # @param outline_level [Integer, nil] Grouping/outline level (0 - 7).
    # @param collapsed [Boolean] Whether the row is collapsed.
    # @return [void]
    # @api public
    #: (Array[untyped] | Hash[untyped, untyped] values, ?cell_styles: untyped, ?row_style: untyped, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool, ?collapsed: bool, ?outline_level: Integer | nil) -> void
    def row(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, custom_height: false, collapsed: false, outline_level: nil)
      warn_deprecated_sheet_method(:row)
      _sheet_row(values, cell_styles, row_style, height, hidden, custom_height, collapsed, outline_level)
    end

    # Appends a row to the worksheet and returns self for chaining.
    #
    # @deprecated Call {WorksheetProxy#<<} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example
    #   s << ["A", 1] << ["B", 2]
    #
    # @param values [Array, Hash] Row cell values.
    # @return [self]
    # @api public
    #: (Array[untyped] | Hash[untyped, untyped] values) -> self
    def <<(values)
      warn_deprecated_sheet_method(:<<)
      _sheet_row(values)
      self
    end

    # Advances the row cursor by count without writing empty row elements.
    #
    # @deprecated Call {#skip_rows} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example Skip multiple rows
    #   s.skip_rows(3)
    #
    # @param count [Integer] Number of rows to skip (must be >= 1).
    # @return [void]
    # @api public
    #: (?Integer count) -> void
    def skip_rows(count = 1)
      warn_deprecated_sheet_method(:skip_rows)
      _sheet_skip_rows(count)
    end

    # Sets column formatting and properties for one or multiple columns.
    #
    # @deprecated Call {#column} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param index [Integer, String, Symbol, Range, Array] Column index (0-based), letter ("A", :A), range, or array.
    # @param width [Float, Integer, nil] Column width in character units (0 - 255).
    # @param hidden [Boolean] Whether the column is hidden.
    # @param custom_width [Boolean] Whether custom width flag is set.
    # @param outline_level [Integer, nil] Grouping/outline level.
    # @param collapsed [Boolean] Whether the column is collapsed.
    # @param style [Integer, Symbol, String, Hash, nil] Column style format or index.
    # @param best_fit [Boolean] Whether the column automatically fits content.
    # @return [void]
    # @api public
    #: (Integer | String | Symbol | Range[Integer | String | Symbol] | Array[Integer | String | Symbol] index, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool, ?outline_level: Integer | nil, ?collapsed: bool, ?style: (Integer | Symbol | String | Hash[Symbol, untyped])?, ?best_fit: bool) -> void
    def column(index, width: nil, hidden: false, custom_width: false, outline_level: nil, collapsed: false, style: nil, best_fit: false)
      warn_deprecated_sheet_method(:column)
      _sheet_column(index, width: width, hidden: hidden, custom_width: custom_width, outline_level: outline_level, collapsed: collapsed, style: style, best_fit: best_fit)
    end

    # Returns column configurations defined for the active worksheet.
    #
    # @deprecated Call {#columns} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Array<Elements::Column>]
    # @api public
    #: () -> Array[Elements::Column]
    def columns
      warn_deprecated_sheet_method(:columns)
      _sheet_columns
    end

    # Groups multiple columns together with outline hierarchy.
    #
    # @deprecated Call {#group_columns} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example Group columns B through D
    #   s.group_columns("B".."D", level: 1)
    #
    # @example Group columns 1 through 3 and collapse
    #   s.group_columns(1..3, level: 1, collapsed: true)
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
      warn_deprecated_sheet_method(:group_columns)
      _sheet_group_columns(index, level: level, collapsed: collapsed, hidden: hidden, width: width, style: style)
    end

    # Groups multiple rows with outline hierarchy with a block.
    #
    # @deprecated Call {#group_rows} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example Group rows with a block
    #   s.group_rows(level: 1, collapsed: true) do
    #     s.row(["Subtotal Item 1"])
    #     s.row(["Subtotal Item 2"])
    #   end
    #
    # @param rows [Range, Array, Integer, nil] Unused in streaming write (streaming rows are written on the fly).
    # @param level [Integer] Grouping outline level (1 to 7).
    # @param collapsed [Boolean] Whether the group is collapsed.
    # @param hidden [Boolean] Whether the rows are hidden.
    # @yield Optional block executed with active group outline settings.
    # @return [void]
    # @api public
    #: (?untyped rows, ?level: Integer, ?collapsed: bool, ?hidden: bool) ?{ (self) -> void } -> void
    def group_rows(rows = nil, level: 1, collapsed: false, hidden: false, &)
      warn_deprecated_sheet_method(:group_rows)
      _sheet_group_rows(rows, level: level, collapsed: collapsed, hidden: hidden, &)
    end

    # Configures or queries worksheet-level outline and grouping view properties.
    #
    # @deprecated Call {#outline_properties} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example Show summary row below detail rows
    #   s.outline_properties(summary_below: true, summary_right: true)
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
      warn_deprecated_sheet_method(:outline_properties)
      _sheet_outline_properties(summary_below: summary_below, summary_right: summary_right, show_outline_symbols: show_outline_symbols, apply_styles: apply_styles, **opts)
    end

    # Sets worksheet outline and grouping view properties.
    #
    # @deprecated Call {#outline_properties=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Outline properties.
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> void
    def outline_properties=(opts)
      warn_deprecated_sheet_method(:outline_properties=)
      self._sheet_outline_properties = opts
    end

    # Adds a chart to the current worksheet.
    #
    # @deprecated Call {#chart} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param type [Symbol, String, nil] Optional chart type (e.g. :bar, :line).
    # @param options [Hash] Chart options.
    # @yield [builder]
    # @yieldparam builder [Xlsxrb::ChartBuilder]
    # @return [void]
    # @api public
    #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> void
    def chart(type = nil, **options, &)
      warn_deprecated_sheet_method(:chart)
      _sheet_chart(type, **options, &)
    end

    # Adds a hyperlink on a cell.
    #
    # @deprecated Call {#hyperlink} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param cell [String] Cell coordinate (e.g. "A1").
    # @param url [String, nil] Target URL.
    # @param display [String, nil] Display text.
    # @param tooltip [String, nil] Tooltip text.
    # @param location [String, nil] Internal location.
    # @return [void]
    # @api public
    #: (String cell, ?(String | Elements::Hyperlink)? url, ?display: String?, ?tooltip: String?, ?location: String?) -> void
    def hyperlink(cell, url = nil, display: nil, tooltip: nil, location: nil)
      warn_deprecated_sheet_method(:hyperlink)
      _sheet_hyperlink(cell, url, display: display, tooltip: tooltip, location: location)
    end

    # Returns the auto-filter range on the active sheet, or nil if none.
    #
    # @deprecated Call {#auto_filter} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def auto_filter
      warn_deprecated_sheet_method(:auto_filter)
      _sheet_auto_filter
    end

    # Sets the auto-filter range for the current worksheet.
    #
    # @deprecated Call {#auto_filter=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param range [String, nil] Cell range (e.g. "A1:E100").
    # @return [String, nil]
    # @api public
    #: (String? range) -> String?
    def auto_filter=(range)
      warn_deprecated_sheet_method(:auto_filter=)
      self._sheet_auto_filter = range
    end

    # Sets filter criteria on an auto-filter column.
    #
    # @deprecated Call {#filter_column} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param col_id [Integer, String, Symbol] 0-based column index relative to auto-filter or column letter ("A", :B).
    # @param filter [Hash] Filter definition.
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col_id, (Hash[untyped, untyped] | Array[untyped]) filter) -> void
    def filter_column(col_id, filter)
      warn_deprecated_sheet_method(:filter_column)
      _sheet_filter_column(col_id, filter)
    end

    # Configures or queries column sort state on the active sheet.
    #
    # @deprecated Call {#sort_state} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param ref [String, nil] The sorted range.
    # @param sort_conditions [Array<Hash>, nil] Sort conditions.
    # @param case_sensitive [Boolean] Whether sorting is case sensitive.
    # @param sort_method [String, nil] Sort method.
    # @param opts [Hash] Additional options.
    # @return [Elements::SortState, nil, void]
    # @api public
    #: () -> Elements::SortState?
    #: (?String? ref, ?Array[Hash[untyped, untyped]]? sort_conditions, ?case_sensitive: bool, ?sort_method: Symbol?, **untyped opts) -> void
    def sort_state(ref = nil, sort_conditions = nil, case_sensitive: false, sort_method: nil, **opts)
      warn_deprecated_sheet_method(:sort_state)
      _sheet_sort_state(ref, sort_conditions, case_sensitive: case_sensitive, sort_method: sort_method, **opts)
    end

    # Sets column sort state on the active sheet.
    #
    # @deprecated Call {#sort_state=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Elements::SortState, Hash, nil] Sort state options.
    # @return [void]
    # @api public
    #: (Elements::SortState | Hash[Symbol, untyped] | nil opts) -> void
    def sort_state=(opts)
      warn_deprecated_sheet_method(:sort_state=)
      self._sheet_sort_state = opts
    end

    # Adds a data validation rule.
    #
    # @deprecated Call {#data_validation} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param sqref [String, nil] Cell range.
    # @param opts [Hash] Validation options (or coordinate keywords: `columns:`, `rows:`, `except_rows:`, `list:`).
    # @yield [data_validation_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?String? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> void
    def data_validation(sqref = nil, **opts, &)
      warn_deprecated_sheet_method(:data_validation)
      _sheet_data_validation(sqref, **opts, &)
    end

    # Adds a conditional formatting rule.
    #
    # @deprecated Call {#conditional_format} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param sqref [String, nil] Cell range (e.g. "A1:A10").
    # @param opts [Hash] Rule options (e.g. `type:`, `operator:`, `formula:`, `dxf:`, `format_id:`, `font_color:`, `fill_color:`, `bold:`, `italic:`).
    # @option opts [Hash] :dxf Hierarchical differential format specification.
    # @option opts [Integer] :format_id Pre-registered differential format index (dxfId).
    # @yield [conditional_format_builder] Optional block for configuration.
    # @return [void]
    # @api public
    #: (?String? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> void
    def conditional_format(sqref = nil, **opts, &)
      warn_deprecated_sheet_method(:conditional_format)
      _sheet_conditional_format(sqref, **opts, &)
    end

    # Adds an Excel Table (ListObject).
    #
    # @deprecated Call {#table} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param ref [String, nil] Table range.
    # @param columns [Array<String>, nil] Column names.
    # @param name [String, nil] Table name.
    # @param display_name [String, nil] Display name.
    # @param style [String, nil] Table style.
    # @param opts [Hash] Additional options.
    # @yield [table_builder] Optional configuration block.
    # @return [void]
    # @api public
    #: (?String? ref, ?columns: untyped, ?name: untyped, ?display_name: untyped, ?style: untyped, **untyped opts) ?{ (TableBuilder) -> void } -> void
    def table(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts, &)
      warn_deprecated_sheet_method(:table)
      _sheet_table(ref, columns: columns, name: name, display_name: display_name, style: style, **opts, &)
    end

    # Adds a Pivot Table.
    #
    # @deprecated Call {#pivot_table} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param source_ref [String] Source data range.
    # @param row_fields [Array<Integer>] 0-based field indices for rows.
    # @param data_fields [Array<Hash>] Data fields.
    # @param column_fields [Array<Integer>, nil] 0-based field indices for columns.
    # @param ref [String, nil] Top-left destination cell (default: "E1").
    # @param name [String, nil] Pivot table name.
    # @param field_names [Array<String>, nil] Override field names.
    # @param items [Hash{Integer => Array}, nil] Items of each field, by 0-based field index.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (untyped source_ref, row_fields: untyped, data_fields: untyped, ?column_fields: untyped, ?ref: untyped, ?name: untyped, ?field_names: untyped, ?items: untyped, **untyped opts) -> void
    def pivot_table(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts)
      warn_deprecated_sheet_method(:pivot_table)
      _sheet_pivot_table(source_ref, row_fields: row_fields, data_fields: data_fields, column_fields: column_fields, ref: ref, name: name, field_names: field_names, items: items, **opts)
    end

    # Adds a comment to a cell.
    #
    # @deprecated Call {#comment} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param cell [String] Cell coordinate (e.g. "A1").
    # @param text [String] Comment text.
    # @param author [String] Author name.
    # @param visible [Boolean] Whether the comment is always shown instead of on hover.
    # @return [void]
    # @api public
    #: (String cell, String text, ?author: ::String, ?visible: bool, ?from_column: Integer?, ?from_column_offset: Integer?, ?from_row: Integer?, ?from_row_offset: Integer?, ?to_column: Integer?, ?to_column_offset: Integer?, ?to_row: Integer?, ?to_row_offset: Integer?) -> void
    def comment(cell, text, author: "Author", visible: false,
                from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
      warn_deprecated_sheet_method(:comment)
      _sheet_comment(
        cell, text, author: author, visible: visible,
                    from_column: from_column, from_column_offset: from_column_offset,
                    from_row: from_row, from_row_offset: from_row_offset,
                    to_column: to_column, to_column_offset: to_column_offset,
                    to_row: to_row, to_row_offset: to_row_offset
      )
    end

    # Adds a threaded comment to a cell.
    #
    # @deprecated Call {#threaded_comment} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param cell [String] Cell coordinate (e.g. "A1").
    # @param text [String] Comment text.
    # @param author [String] Author name.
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
      warn_deprecated_sheet_method(:threaded_comment)
      _sheet_threaded_comment(cell, text, author: author, created_at: created_at, id: id, parent_id: parent_id, resolved: resolved, author_id: author_id, provider_id: provider_id)
    end

    # Adds a sparkline group.
    #
    # @deprecated Call {#sparkline_group} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param sparklines [Array<Hash>] Sparkline definitions.
    # @param type [String, nil] "line", "column", or "stacked".
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (sparklines: untyped, ?type: Symbol?, **untyped opts) -> void
    def sparkline_group(sparklines:, type: nil, **opts)
      warn_deprecated_sheet_method(:sparkline_group)
      _sheet_sparkline_group(sparklines: sparklines, type: type, **opts)
    end

    # Merges a range of cells into a single cell.
    #
    # @deprecated Call {#merge} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example
    #   s.merge("A1:C1")
    #
    # @param range [String] Cell range (e.g. "A1:B2").
    # @return [void]
    # @api public
    #: (String range) -> void
    def merge(range)
      warn_deprecated_sheet_method(:merge)
      _sheet_merge(range)
    end

    # Configures or queries freeze panes (<pane state="frozen">).
    #
    # @deprecated Call {#freeze_pane} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param row [Integer, nil] Number of rows to freeze.
    # @param column [Integer, String, nil] Number of columns to freeze.
    # @param top_left_cell [String, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [String, Symbol, nil] Active pane identifier.
    # @return [Elements::FreezePane, nil, void]
    # @api public
    #: () -> Elements::FreezePane?
    #: (?row: Integer | nil, ?column: (Integer | String)?, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
    def freeze_pane(row: nil, column: nil, top_left_cell: nil, active_pane: nil)
      warn_deprecated_sheet_method(:freeze_pane)
      _sheet_freeze_pane(row: row, column: column, top_left_cell: top_left_cell, active_pane: active_pane)
    end

    # Sets or clears freeze pane configuration.
    #
    # @deprecated Call {#freeze_pane=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Elements::FreezePane, Hash, nil] Freeze pane options.
    # @return [void]
    # @api public
    #: (Elements::FreezePane | Hash[Symbol, untyped] | nil opts) -> void
    def freeze_pane=(opts)
      warn_deprecated_sheet_method(:freeze_pane=)
      self._sheet_freeze_pane = opts
    end

    # Splits window panes without freezing or queries split pane settings (<pane>).
    #
    # @deprecated Call {#split_pane} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param x_split [Integer, nil] Horizontal split in points.
    # @param y_split [Integer, nil] Vertical split in points.
    # @param top_left_cell [String, nil] Top-left cell reference in bottom-right pane.
    # @param active_pane [String, Symbol, nil] Active pane identifier.
    # @return [Elements::SplitPane, nil, void]
    # @api public
    #: () -> Elements::SplitPane?
    #: (?x_split: Integer | nil, ?y_split: Integer | nil, ?top_left_cell: String?, ?active_pane: Symbol?) -> void
    def split_pane(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil)
      warn_deprecated_sheet_method(:split_pane)
      _sheet_split_pane(x_split: x_split, y_split: y_split, top_left_cell: top_left_cell, active_pane: active_pane)
    end

    # Sets or clears split pane configuration.
    #
    # @deprecated Call {#split_pane=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Elements::SplitPane, Hash, nil] Split pane options.
    # @return [void]
    # @api public
    #: (Elements::SplitPane | Hash[Symbol, untyped] | nil opts) -> void
    def split_pane=(opts)
      warn_deprecated_sheet_method(:split_pane=)
      self._sheet_split_pane = opts
    end

    # Sets or queries the active cell selection on the current sheet (<selection>).
    #
    # @deprecated Call {#selection} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param active_cell [String, nil] Active cell reference (e.g. "A1") or range (e.g. "A1:D10").
    # @param sqref [String, nil] Selection range.
    # @param pane [String, Symbol, nil] Target pane.
    # @return [Elements::Selection, Array<Elements::Selection>, nil, void]
    # @api public
    #: () -> (Elements::Selection | Array[Elements::Selection])?
    #: (?String? active_cell, ?sqref: String?, ?pane: Symbol?) -> void
    def selection(active_cell = nil, sqref: nil, pane: nil)
      warn_deprecated_sheet_method(:selection)
      _sheet_selection(active_cell, sqref: sqref, pane: pane)
    end

    # Sets or clears the selection configuration.
    #
    # @deprecated Call {#selection=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Elements::Selection, Array<Elements::Selection, Hash>, Hash, nil]
    # @return [void]
    # @api public
    #: (Elements::Selection | Array[Elements::Selection | Hash[Symbol, untyped]] | Hash[Symbol, untyped] | nil opts) -> void
    def selection=(opts)
      warn_deprecated_sheet_method(:selection=)
      self._sheet_selection = opts
    end

    # Configures or queries page margins in inches for printing (<pageMargins>).
    #
    # @deprecated Call {#page_margins} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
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
      warn_deprecated_sheet_method(:page_margins)
      _sheet_page_margins(left: left, right: right, top: top, bottom: bottom, header: header, footer: footer)
    end

    # Sets or clears page margins configuration.
    #
    # @deprecated Call {#page_margins=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::PageMargins, nil]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageMargins | nil opts) -> void
    def page_margins=(opts)
      warn_deprecated_sheet_method(:page_margins=)
      self._sheet_page_margins = opts
    end

    # Configures or queries page setup configuration (<pageSetup>).
    #
    # @deprecated Call {#page_setup} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Page setup options (e.g. orientation: :landscape).
    # @return [Elements::PageSetup, void]
    # @api public
    #: () -> Elements::PageSetup
    #: (**untyped opts) -> void
    def page_setup(**opts)
      warn_deprecated_sheet_method(:page_setup)
      _sheet_page_setup(**opts)
    end

    # Sets page setup configuration.
    #
    # @deprecated Call {#page_setup=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::PageSetup]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PageSetup opts) -> void
    def page_setup=(opts)
      warn_deprecated_sheet_method(:page_setup=)
      self._sheet_page_setup = opts
    end

    # Configures or queries headers and footers for printing (<headerFooter>).
    #
    # @deprecated Call {#header_footer} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Header/footer options.
    # @return [Elements::HeaderFooter, void]
    # @api public
    #: () -> Elements::HeaderFooter
    #: (**untyped opts) -> void
    def header_footer(**opts)
      warn_deprecated_sheet_method(:header_footer)
      _sheet_header_footer(**opts)
    end

    # Sets header and footer configuration.
    #
    # @deprecated Call {#header_footer=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::HeaderFooter]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::HeaderFooter opts) -> void
    def header_footer=(opts)
      warn_deprecated_sheet_method(:header_footer=)
      self._sheet_header_footer = opts
    end

    # Configures or queries print options (<printOptions>).
    #
    # @deprecated Call {#print_options} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Additional print options.
    # @return [Elements::PrintOptions, void]
    # @api public
    #: () -> Elements::PrintOptions
    #: (**untyped opts) -> void
    def print_options(**opts)
      warn_deprecated_sheet_method(:print_options)
      _sheet_print_options(**opts)
    end

    # Replaces print options with the given hash or {Elements::PrintOptions} object.
    #
    # @deprecated Call {#print_options=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::PrintOptions]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::PrintOptions opts) -> void
    def print_options=(opts)
      warn_deprecated_sheet_method(:print_options=)
      self._sheet_print_options = opts
    end

    # Sets or queries sheet-level protection with optional password hashing (<sheetProtection>).
    #
    # @deprecated Call {#sheet_protection} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Protection options.
    # @return [Elements::SheetProtection, nil, void]
    # @api public
    #: () -> Elements::SheetProtection?
    #: (**untyped opts) -> void
    def sheet_protection(**opts)
      warn_deprecated_sheet_method(:sheet_protection)
      _sheet_sheet_protection(**opts)
    end

    # Sets or clears sheet protection configuration.
    #
    # @deprecated Call {#sheet_protection=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Elements::SheetProtection, Hash, Boolean, nil]
    # @return [void]
    # @api public
    #: (Elements::SheetProtection | Hash[Symbol, untyped] | bool | nil opts) -> void
    def sheet_protection=(opts)
      warn_deprecated_sheet_method(:sheet_protection=)
      self._sheet_sheet_protection = opts
    end

    # Inserts an embedded image into the active sheet.
    #
    # @deprecated Call {#image} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param file_data [String] Binary image data.
    # @param ext [String, Symbol, nil] Optional expected image extension; auto-detected from bytes when nil.
    # @param from_column [Integer, nil] Top-left starting column.
    # @param from_row [Integer] Top-left starting row.
    # @param to_column [Integer, nil] Bottom-right ending column.
    # @param to_row [Integer] Bottom-right ending row.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO file_data, ?extension: (String | Symbol)?, ?from_column: ::Integer?, ?from_row: ::Integer, ?to_column: ::Integer?, ?to_row: ::Integer, **untyped opts) -> void
    def image(file_data, extension: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 10, **opts)
      warn_deprecated_sheet_method(:image)
      _sheet_image(file_data, extension: extension, from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row, **opts)
    end

    # Worksheet background image (<picture>).
    #
    # @deprecated Call {#background_image} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Elements::BackgroundImage, nil]
    # @api public
    #: () -> Elements::BackgroundImage?
    def background_image
      warn_deprecated_sheet_method(:background_image)
      _sheet_background_image
    end

    # Sets the worksheet background image (<picture>).
    #
    # @deprecated Call {#background_image=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param val [String, Pathname, IO, StringIO, Hash, Elements::Image, nil] Image data, or a Hash with +:data+ and +:extension+.
    # @return [untyped]
    # @api public
    #: (untyped val) -> untyped
    def background_image=(val)
      warn_deprecated_sheet_method(:background_image=)
      self._sheet_background_image = val
    end

    # Embeds an image into a print header or footer slot (<legacyDrawingHF>).
    #
    # @deprecated Call {#header_footer_image} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param data [String, Pathname, IO, StringIO] Raw binary image bytes, Pathname, or readable IO.
    # @param position [Symbol] Target header/footer slot.
    # @param extension [String, Symbol, nil] Optional expected image format extension; auto-detected from bytes when nil.
    # @return [void]
    # @api public
    #: (String | Pathname | IO | StringIO data, ?position: Symbol, ?extension: (String | Symbol)?) -> void
    def header_footer_image(data, position: :left_header, extension: nil)
      warn_deprecated_sheet_method(:header_footer_image)
      _sheet_header_footer_image(data, position: position, extension: extension)
    end

    # Inserts a drawing shape.
    #
    # @deprecated Call {#shape} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param preset [String] Preset shape name.
    # @param text [String, nil] Label text.
    # @param from_column [Integer, nil] Top-left column.
    # @param from_row [Integer] Top-left row.
    # @param to_column [Integer, nil] Bottom-right column.
    # @param to_row [Integer] Bottom-right row.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (?preset: Symbol, ?text: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer, **untyped opts) -> void
    def shape(preset: :rect, text: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 5, **opts)
      warn_deprecated_sheet_method(:shape)
      _sheet_shape(preset: preset, text: text, from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row, **opts)
    end

    # Gets the sheet visibility state (:visible, :hidden, or :very_hidden).
    #
    # @deprecated Call {#state} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Symbol]
    # @api public
    #: () -> Symbol
    def state
      warn_deprecated_sheet_method(:state)
      _sheet_state
    end

    # Sets the sheet visibility state (:visible, :hidden, or :very_hidden).
    #
    # @deprecated Call {#state=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param new_state [Symbol, String] The new state.
    # @return [Symbol]
    # @api public
    #: (Symbol new_state) -> Symbol
    def state=(new_state)
      warn_deprecated_sheet_method(:state=)
      self._sheet_state = new_state
    end

    # Gets the tab color of the current worksheet.
    #
    # @deprecated Call {#tab_color} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Elements::Color, nil]
    # @api public
    #: () -> Elements::Color?
    def tab_color
      warn_deprecated_sheet_method(:tab_color)
      _sheet_tab_color
    end

    # Sets the tab color of the current worksheet.
    #
    # @deprecated Call {#tab_color=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param spec [Elements::Color, String, Symbol, Hash, nil] Tab color specification.
    # @return [Elements::Color, nil]
    # @api public
    #: (Elements::Color | String | Symbol | Hash[Symbol, untyped] | nil spec) -> Elements::Color?
    def tab_color=(spec)
      warn_deprecated_sheet_method(:tab_color=)
      __send__(:_sheet_tab_color=, spec)
    end

    # Configures or queries sheet properties (<sheetPr>).
    #
    # @deprecated Call {#sheet_properties} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Additional sheet properties.
    # @return [Elements::SheetProperties, void]
    # @api public
    #: () -> Elements::SheetProperties
    #: (**untyped opts) -> void
    def sheet_properties(**opts)
      warn_deprecated_sheet_method(:sheet_properties)
      _sheet_sheet_properties(**opts)
    end

    # Replaces worksheet properties with the given hash or {Elements::SheetProperties} object.
    #
    # @deprecated Call {#sheet_properties=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::SheetProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetProperties opts) -> void
    def sheet_properties=(opts)
      warn_deprecated_sheet_method(:sheet_properties=)
      self._sheet_sheet_properties = opts
    end

    # Configures or queries sheet view display properties (<sheetView>).
    #
    # @deprecated Call {#sheet_view} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Additional view properties.
    # @return [Elements::SheetView, void]
    # @api public
    #: () -> Elements::SheetView
    #: (**untyped opts) -> void
    def sheet_view(**opts)
      warn_deprecated_sheet_method(:sheet_view)
      _sheet_sheet_view(**opts)
    end

    # Replaces sheet view properties with the given hash or {Elements::SheetView} object.
    #
    # @deprecated Call {#sheet_view=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::SheetView]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetView opts) -> void
    def sheet_view=(opts)
      warn_deprecated_sheet_method(:sheet_view=)
      self._sheet_sheet_view = opts
    end

    # Configures or queries sheet format properties (<sheetFormatPr>).
    #
    # @deprecated Call {#sheet_format} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash] Keyword arguments for sheet format properties.
    # @return [Elements::SheetFormat, void]
    # @api public
    #: () -> Elements::SheetFormat
    #: (**untyped opts) -> void
    def sheet_format(**opts)
      warn_deprecated_sheet_method(:sheet_format)
      _sheet_sheet_format(**opts)
    end

    # Replaces sheet format properties with the given hash or {Elements::SheetFormat} object.
    #
    # @deprecated Call {#sheet_format=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param opts [Hash, Elements::SheetFormat]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::SheetFormat opts) -> void
    def sheet_format=(opts)
      warn_deprecated_sheet_method(:sheet_format=)
      self._sheet_sheet_format = opts
    end

    # Inserts a horizontal page break after the given 0-based row.
    #
    # @deprecated Call {#row_break} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param row_index [Integer] 0-based row index.
    # @return [void]
    # @api public
    #: (Integer row_index) -> void
    def row_break(row_index)
      warn_deprecated_sheet_method(:row_break)
      _sheet_row_break(row_index)
    end

    # Inserts a vertical page break after the given column.
    #
    # @deprecated Call {#column_break} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param col [Integer, String, Symbol] 0-based column index or letter ("B", :B).
    # @return [void]
    # @api public
    #: (Integer | String | Symbol col) -> void
    def column_break(col)
      warn_deprecated_sheet_method(:column_break)
      _sheet_column_break(col)
    end

    # Adds a protected range to the current sheet.
    #
    # @deprecated Call {#protected_range} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param name [String] Name of the protected range.
    # @param sqref [String] Cell range (e.g. "A1:B10").
    # @param password [String, nil] Optional password or hash.
    # @param opts [Hash] Additional options.
    # @return [void]
    # @api public
    #: (String name, String sqref, ?password: String?, **untyped opts) -> void
    def protected_range(name, sqref, password: nil, **opts)
      warn_deprecated_sheet_method(:protected_range)
      _sheet_protected_range(name, sqref, password: password, **opts)
    end

    # Adds a cell watch to the current sheet.
    #
    # @deprecated Call {#cell_watch} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param ref [String] Cell reference (e.g. "A1").
    # @return [void]
    # @api public
    #: (String ref) -> void
    def cell_watch(ref)
      warn_deprecated_sheet_method(:cell_watch)
      _sheet_cell_watch(ref)
    end

    # Adds an ignored error entry to the current sheet.
    #
    # @deprecated Call {#ignored_error} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param sqref [String] Cell range reference (e.g. "A1" or "A1:B10").
    # @param opts [Hash] Error check flags to ignore.
    # @return [void]
    # @api public
    #: (String sqref, ?eval_error: bool, ?two_digit_text_year: bool, ?number_stored_as_text: bool, ?formula: bool, ?formula_range: bool, ?unlocked_formula: bool, ?empty_cell_reference: bool, ?list_data_validation: bool, ?calculated_column: bool) -> void
    def ignored_error(sqref, **opts)
      warn_deprecated_sheet_method(:ignored_error)
      _sheet_ignored_error(sqref, **opts)
    end

    # Returns the ignored error entries configured for the current sheet.
    #
    # @deprecated Call {#ignored_errors} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Array<Elements::IgnoredError>]
    # @api public
    #: () -> Array[Elements::IgnoredError]
    def ignored_errors
      warn_deprecated_sheet_method(:ignored_errors)
      _sheet_ignored_errors
    end

    # Phonetic (furigana) guide properties for the current sheet.
    #
    # @deprecated Call {#phonetic_properties} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Elements::PhoneticProperties, nil]
    # @api public
    #: () -> Elements::PhoneticProperties?
    def phonetic_properties
      warn_deprecated_sheet_method(:phonetic_properties)
      _sheet_phonetic_properties
    end

    # Sets phonetic (furigana) guide properties for the current sheet.
    #
    # @deprecated Call {#phonetic_properties=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param spec [Hash, Integer, nil]
    # @return [Hash[Symbol, untyped], Integer, nil]
    # @api public
    #: (Hash[Symbol, untyped] | Integer | nil spec) -> (Hash[Symbol, untyped] | Integer | nil)
    def phonetic_properties=(spec)
      warn_deprecated_sheet_method(:phonetic_properties=)
      self._sheet_phonetic_properties = spec
    end

    # Gets the internal code name of the current worksheet (or workbook if no sheet is open).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      if @current_sheet.nil?
        @workbook_properties[:code_name]
      else
        @current_sheet_properties[:code_name]
      end
    end

    # Sets the internal code name of the current worksheet (or workbook if no sheet is open).
    #
    # @param val [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil val) -> String?
    def code_name=(val)
      if @current_sheet.nil?
        @workbook_properties[:code_name] = val&.to_s
      else
        check_sheet_setting_before_rows!("code_name=")
        @current_sheet_properties[:code_name] = val&.to_s
      end
    end

    # Returns whether page setup fits content to page width/height for the current sheet.
    #
    # @deprecated Call {#fit_to_page?} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def fit_to_page?
      warn_deprecated_sheet_method(:fit_to_page?)
      _sheet_fit_to_page?
    end

    # Sets whether page setup fits content to page width/height for the current sheet.
    #
    # @deprecated Call {#fit_to_page=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param enabled [Boolean, nil] Whether to fit to page.
    # @return [Boolean]
    # @api public
    #: (bool? enabled) -> bool?
    def fit_to_page=(enabled)
      warn_deprecated_sheet_method(:fit_to_page=)
      self._sheet_fit_to_page = enabled
    end

    # Worksheet calculation properties (<sheetCalcPr>) for the current sheet.
    #
    # @deprecated Call {#sheet_calc_properties} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @example Instruct Excel to recalculate formulas when loading sheet
    #   s.sheet_calc_properties = { full_calc_on_load: true }
    #
    # @return [Elements::SheetCalcProperties, nil, void]
    # @api public
    #: () -> Elements::SheetCalcProperties?
    #: (**untyped opts) -> void
    def sheet_calc_properties(**opts)
      warn_deprecated_sheet_method(:sheet_calc_properties)
      _sheet_sheet_calc_properties(**opts)
    end

    # Sets worksheet calculation properties (<sheetCalcPr>) for the current sheet.
    #
    # @deprecated Call {#sheet_calc_properties=} on the {WorksheetProxy} yielded by {#sheet} instead. Removed in 0.3.0.
    # @param spec [Hash, Elements::SheetCalcProperties, nil] Calculation properties hash or value object.
    # @return [Hash, Elements::SheetCalcProperties, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::SheetCalcProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalcProperties | nil)
    def sheet_calc_properties=(spec)
      warn_deprecated_sheet_method(:sheet_calc_properties=)
      self._sheet_sheet_calc_properties = spec
    end

    # --- Workbook-Level Methods ---

    # Adds a defined name.
    #
    # @param name [String] The defined name.
    # @param value [Object, nil] The formula or value expression.
    # @param sheet [String, nil] Reference sheet name.
    # @param scope [String, Symbol, nil] Local scope sheet name or :workbook.
    # @param hidden [Boolean] Whether the defined name is hidden.
    # @param columns [Integer, String, nil] Column index or letter for coordinate-based reference.
    # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference.
    # @param range [String, nil] Cell range reference.
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?sheet: String?, ?scope: (String | Symbol)?, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped) -> void
    def defined_name(name, value = nil, sheet: nil, scope: nil, hidden: false, columns: nil, rows: nil, range: nil)
      local_sheet = DslHelpers.resolve_defined_name_scope(scope)
      if @strict_excel_mode
        DslHelpers.validate_defined_name!(name)
        DslHelpers.check_duplicate_defined_name!(name, local_sheet, @defined_names)
      end
      normalized_val = DslHelpers.normalize_defined_name_value(value, sheet: sheet, columns: columns, rows: rows, range: range)
      entry = { name: name, value: normalized_val, hidden: hidden }
      if local_sheet
        # local_sheet_id will be resolved at close time
        entry[:local_sheet_name] = local_sheet
      end
      @defined_names << entry
    end

    # Returns workbook-level defined names.
    #
    # @return [Array<Elements::DefinedName>]
    # @api public
    #: () -> Array[Elements::DefinedName]
    def defined_names
      @defined_names.map { |dn| dn.is_a?(Elements::DefinedName) ? dn : Elements::DefinedName.new(**dn) }
    end

    # Sets or returns workbook protection settings.
    #
    # @param opts [Hash] Protection options.
    # @return [Elements::WorkbookProtection, nil, void]
    # @api public
    #: (**String | Integer | bool | nil opts) -> (Elements::WorkbookProtection | nil)
    def workbook_protection(**opts)
      if opts.empty?
        @workbook_protection ? Elements::WorkbookProtection.new(**@workbook_protection) : nil
      else
        @workbook_protection = DslHelpers.normalize_workbook_protection(opts)
        nil
      end
    end

    # Sets workbook protection settings.
    #
    # @param opts [Hash, Elements::MetadataRecord, nil]
    # @return [void]
    # @api public
    #: (untyped opts) -> void
    def workbook_protection=(opts)
      @workbook_protection = opts.is_a?(Elements::MetadataRecord) ? opts.to_h : (opts && DslHelpers.normalize_workbook_protection(opts))
    end

    # Configures or queries core document properties.
    #
    # When called with no arguments, returns the {Elements::CoreProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @param opts [Hash] Core properties map.
    # @return [Elements::CoreProperties, void]
    # @api public
    #: () -> Elements::CoreProperties
    #: (**untyped opts) -> void
    def core_properties(**opts)
      return Elements::CoreProperties.new(**@core_properties) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::CoreProperties, opts)
      validated[:created] = Elements::CoreProperties.parse_timestamp(validated[:created], name: :created) if validated.key?(:created)
      validated[:modified] = Elements::CoreProperties.parse_timestamp(validated[:modified], name: :modified) if validated.key?(:modified)
      @core_properties.merge!(validated)
      nil
    end

    # Replaces core document properties.
    #
    # @param props [Hash, Elements::CoreProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::CoreProperties props) -> void
    def core_properties=(props)
      h = props.respond_to?(:to_h) ? props.to_h : (props || {})
      validated = DslHelpers.validate_strict_keywords(Elements::CoreProperties, h)
      validated[:created] = Elements::CoreProperties.parse_timestamp(validated[:created], name: :created) if validated.key?(:created)
      validated[:modified] = Elements::CoreProperties.parse_timestamp(validated[:modified], name: :modified) if validated.key?(:modified)
      @core_properties = validated
      nil
    end

    # Configures or queries application document properties.
    #
    # When called with no arguments, returns the {Elements::AppProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @param opts [Hash] Application properties map.
    # @return [Elements::AppProperties, void]
    # @api public
    #: () -> Elements::AppProperties
    #: (**untyped opts) -> void
    def app_properties(**opts)
      return Elements::AppProperties.new(**@app_properties) if opts.empty?

      @app_properties.merge!(DslHelpers.normalize_app_properties(opts))
      nil
    end

    # Replaces application document properties.
    #
    # @param props [Hash, Elements::AppProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::AppProperties props) -> void
    def app_properties=(props)
      h = props.respond_to?(:to_h) ? props.to_h : (props || {})
      @app_properties = DslHelpers.normalize_app_properties(h)
      nil
    end

    # Adds a custom document property.
    #
    # @param name [String] Property name.
    # @param value [String, Integer, Float, Boolean, Time] Property value.
    # @param type [Symbol, nil] Value type (:string, :integer, :float, :boolean, :date); inferred from +value+ when omitted.
    # @param link_target [String, nil] Optional bookmark or named-range link target.
    # @return [void]
    # @raise [ArgumentError] In +strict_excel_mode+, if +name+ differs only by letter case from the
    #   name of a property given earlier. Excel takes the two for one name and does not open the file.
    # @api public
    #: (String name, String | Integer | Float | bool | Time | Date value, ?type: ::Symbol?, ?link_target: String?) -> void
    def custom_property(name, value, type: nil, link_target: nil)
      raise ArgumentError, "custom property value must not be nil" if value.nil?

      DslHelpers.check_custom_property_name!(name.to_s, @custom_properties.map(&:name)) if @strict_excel_mode

      # simplecov:disable
      # Edge case / untested delegation block
      prop = Elements::CustomProperty.new(name: name.to_s, value: value, type: type, link_target: link_target)
      @custom_properties << prop
      # simplecov:enable
    end

    # Returns custom document properties.
    #
    # @return [Hash<String, Elements::CustomProperty>]
    # @api public
    #: () -> Hash[String, Elements::CustomProperty]
    def custom_properties
      @custom_properties.to_h do |cp|
        prop = if cp.is_a?(Elements::CustomProperty)
                 cp
               else
                 val = cp.key?(:value) ? cp[:value] : cp["value"]
                 Elements::CustomProperty.new(
                   name: (cp[:name] || cp["name"]).to_s,
                   value: val,
                   type: cp[:type] || cp["type"],
                   link_target: cp[:link_target] || cp["link_target"]
                 )
               end
        [prop.name.to_s, prop]
      end.freeze
    end

    # Finalizes and writes all streaming sheet contents to the destination target.
    # Closing a writer that is already closed does nothing.
    #
    # @return [void]
    # @api public
    #: () -> untyped
    def close
      return if @closed

      raise ArgumentError, "Workbook must contain at least one sheet (Excel limitation)" if @strict_excel_mode && @sheets.empty? && @current_sheet.nil?

      flush_current_sheet

      raise ArgumentError, "Workbook must contain at least one visible sheet (Excel limitation)" if @strict_excel_mode && @sheets.none? { |s| (s.is_a?(Hash) ? s[:state] : s.state) == :visible }

      styles_definition = {
        fonts: @style_writer.fonts.dup,
        fills: @style_writer.fills.dup,
        borders: @style_writer.borders.dup,
        xf_entries: @style_writer.xf_entries.dup,
        num_fmts: @style_writer.num_fmts.dup,
        dxfs: @dxfs || []
      }
      if @has_named_cell_styles
        styles_definition[:cell_style_xfs] = @style_writer.cell_style_xfs.dup
        styles_definition[:cell_styles] = @style_writer.cell_style_names.dup
      end

      resolved_names = resolve_defined_names(@defined_names, @sheets)
      if @strict_excel_mode && !resolved_names.empty?
        all_tables = @sheets.flat_map { |s| s[:tables] || [] }
        DslHelpers.check_table_defined_name_collisions!(all_tables, resolved_names)
      end

      wb_view = @workbook_view.dup
      wb_view[:active_sheet_index] = @active_sheet unless @active_sheet.nil?
      wb_view[:first_sheet_index] = @first_sheet unless @first_sheet.nil?

      wb_writer = Ooxml::WorkbookWriter.new(
        sheets: @sheets,
        shared_strings: @sst,
        shared_strings_index: @sst_index,
        styles: styles_definition,
        defined_names: resolved_names.empty? ? nil : resolved_names,
        core_properties: @core_properties.empty? ? nil : @core_properties,
        app_properties: @app_properties.empty? ? nil : @app_properties,
        custom_properties: @custom_properties.empty? ? nil : @custom_properties,
        workbook_protection: @workbook_protection,
        workbook_properties: @workbook_properties,
        workbook_view: wb_view,
        calc_properties: @calc_properties
      )
      wb_writer.write_package_parts(@zip)

      @zip.close
      @io.close if @owns_io && !@io.closed?
    ensure
      @closed = true
      cleanup!
    end

    # Explicitly cleans up any resources if not already closed.
    #
    # @return [void]
    # @api private
    #: () -> void
    def cleanup!
      if @zip && !@zip.instance_variable_get(:@closed)
        begin
          @zip.close
        rescue StandardError
          nil
        end
      end
      return unless @owns_io && @io && !@io.closed?

      begin
        @io.close
      rescue StandardError
        nil
      end
    end

    private

    #: () -> void
    def check_open!
      raise Error, "The workbook is closed: define its sheets and styles inside the block given to Xlsxrb.write" if @closed
    end

    #: (Symbol method_name) -> void
    def warn_deprecated_sheet_method(method_name)
      Deprecation.warn(
        "StreamWriter##{method_name} is deprecated and will be removed in 0.3.0; call #{method_name} on the sheet yielded by StreamWriter#sheet instead.",
        uplevel: 2
      )
    end

    # rubocop:disable Style/OptionalBooleanParameter
    #: (Array[untyped] | Hash[untyped, untyped] values, ?untyped cell_styles, ?untyped row_style, ?(Float | Integer | nil) height, ?bool hidden, ?bool custom_height, ?bool collapsed, ?(Integer | nil) outline_level) -> void
    def _sheet_row(values, cell_styles = nil, row_style = nil, height = nil, hidden = false, custom_height = false, collapsed = false, outline_level = nil)
      sheet if @current_sheet.nil?

      # Most rows give none of these options, so the check is skipped for them.
      options_given = height || hidden || custom_height || collapsed || outline_level
      Elements::AttributeTypes.check!(Elements::Row, { height: height, hidden: hidden, custom_height: custom_height, collapsed: collapsed, outline_level: outline_level }) if options_given
      row_index = @current_row_index
      DslHelpers.validate_row_bounds!(row_index, height, strict_excel_mode: @strict_excel_mode)
      @current_row_index += 1

      values = DslHelpers.normalize_row_values(values)
      cell_styles = DslHelpers.normalize_row_styles(cell_styles)
      check_style_names!(cell_styles) if cell_styles
      check_style_name!(row_style)

      if @current_charts && !@current_charts.empty?
        @current_cells ||= {}
        row_num = row_index + 1
        values.each_with_index do |val, col_idx|
          next if val.nil?

          addr = "#{Elements::Cell._column_letter(col_idx)}#{row_num}"
          @current_cells[addr] = val
        end
      end

      raise ArgumentError, "Row contains #{values.length} columns, exceeding Excel limit of 16_384 columns" if @strict_excel_mode && values.length > 16_384

      row_style_id = if row_style.is_a?(Hash)
                       inline_name = "__inline_row_#{row_style.hash}"
                       style(inline_name, **row_style) unless @style_name_to_id.key?(inline_name)
                       @style_name_to_id[inline_name]
                     else
                       row_style
                     end
      if cell_styles.is_a?(Array) && cell_styles.any?(Hash)
        cell_styles = cell_styles.map do |cell_style|
          if cell_style.is_a?(Hash)
            inline_cell_name = "__inline_#{cell_style.hash}"
            style(inline_cell_name, **cell_style) unless @style_name_to_id.key?(inline_cell_name)
            inline_cell_name
          else
            cell_style
          end
        end
      end
      if cell_styles || row_style || !@current_column_style_names.empty?
        cell_styles = with_date_style_variants(values, cell_styles, row_style.is_a?(Hash) ? inline_name : row_style)
      end

      effective_outline = outline_level || @current_row_outline_level
      effective_collapsed = collapsed || @current_row_collapsed
      effective_hidden = hidden || @current_row_hidden

      attrs = nil
      if height || effective_hidden || effective_outline || effective_collapsed || row_style_id
        attrs = {}
        attrs[:height] = height if height
        attrs[:hidden] = true if effective_hidden
        attrs[:custom_height] = custom_height || !height.nil?
        attrs[:collapsed] = true if effective_collapsed
        attrs[:outline_level] = effective_outline if effective_outline
        attrs[:style_index] = row_style_id if row_style_id
      end

      @current_row_writer.write_row_values(row_index, values, styles: cell_styles, style_map: @style_name_to_id, sst: @sst, sst_index: @sst_index, attrs: attrs)
      start_sheet_entry if !@sheet_entry_started && @current_row_buffer.bytesize >= 65_536
    end
    # rubocop:enable Style/OptionalBooleanParameter

    def _sheet_skip_rows(count = 1)
      raise ArgumentError, "count must be positive: #{count.inspect}" if !count.is_a?(Integer) || count < 1

      sheet if @current_sheet.nil?
      @current_row_index += count
      nil
    end

    def _sheet_column(index, width: nil, hidden: false, custom_width: false, outline_level: nil, collapsed: false, style: nil, best_fit: false)
      Elements::AttributeTypes.check!(Elements::Column, { width: width, hidden: hidden, custom_width: custom_width, outline_level: outline_level, collapsed: collapsed, best_fit: best_fit })
      raise ArgumentError, "Column width #{width} must be between 0 and 255 characters (Excel limitation)" if @strict_excel_mode && width && (width.negative? || width > 255)

      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("column")

      DslHelpers.check_style_name!(style, @style_name_to_id)
      style_id = if style.is_a?(Hash)
                   inline_name = "__inline_col_#{style.hash}"
                   style(inline_name, **style) unless @style_name_to_id.key?(inline_name)
                   @style_name_to_id[inline_name]
                 elsif @style_name_to_id && style
                   @style_name_to_id[style] || @style_name_to_id[style.to_s] || style
                 else
                   style
                 end
      style_name = if style.is_a?(Hash)
                     inline_name
                   elsif style.is_a?(String) || style.is_a?(Symbol)
                     style.to_s
                   end
      DslHelpers.normalize_column_indices(index).each do |idx|
        if style_name
          @current_column_style_names[idx] = style_name
        elsif style
          @current_column_style_names.delete(idx)
        end
        existing = @current_columns.find { |c| c[:index] == idx }
        if existing
          existing[:width] = width.to_f unless width.nil?
          existing[:custom_width] = true if custom_width || !width.nil?
          existing[:hidden] = hidden if hidden
          existing[:outline_level] = outline_level unless outline_level.nil?
          existing[:collapsed] = true if collapsed
          existing[:best_fit] = true if best_fit
          if style_id
            existing[:style] = style_id
            @current_row_writer&.set_column_style(idx, style_id)
          end
        else
          entry = { index: idx, width: width&.to_f, hidden: hidden, custom_width: custom_width || !width.nil?, outline_level: outline_level }
          entry[:collapsed] = true if collapsed
          entry[:best_fit] = true if best_fit
          if style_id
            entry[:style] = style_id
            @current_row_writer&.set_column_style(idx, style_id)
          end
          @current_columns << entry
        end
      end
      @current_columns.sort_by! { |c| c[:index] }
      nil
    end

    def _sheet_columns
      ensure_sheet_started!
      @current_columns.map do |c|
        if c.is_a?(Elements::Column)
          c
        else
          idx = c[:index]
          style_idx = c[:style] || c[:style_index]
          unmapped = c.except(:index, :width, :hidden, :custom_width, :outline_level, :style, :style_index, :collapsed, :best_fit)
          Elements::Column.new(
            index: idx,
            width: c[:width],
            hidden: c[:hidden] ? true : false,
            custom_width: c[:custom_width] ? true : false,
            outline_level: c[:outline_level],
            style_index: style_idx,
            collapsed: c[:collapsed] ? true : false,
            best_fit: c[:best_fit] ? true : false,
            unmapped_data: unmapped
          )
        end
      end
    end

    def _sheet_group_columns(index, level: 1, collapsed: false, hidden: false, width: nil, style: nil)
      _sheet_column(index, outline_level: level, collapsed: collapsed, hidden: hidden, width: width, style: style)
    end

    #: (?untyped rows, ?level: Integer, ?collapsed: bool, ?hidden: bool) ?{ (StreamWriter) -> void } -> nil
    def _sheet_group_rows(rows = nil, level: 1, collapsed: false, hidden: false)
      _ = rows
      Elements::AttributeTypes.check!(Elements::Row, { outline_level: level, collapsed: collapsed, hidden: hidden })
      unless block_given?
        raise ArgumentError, "group_rows needs a block on a stream writer: rows are grouped as they are written. " \
                             "Write the rows of the group inside the block."
      end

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
      nil
    end

    def _sheet_outline_properties(summary_below: nil, summary_right: nil, show_outline_symbols: nil, apply_styles: nil, **opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("outline_properties") unless summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      return (@current_sheet_properties[:outline_properties] || {}).merge(@current_sheet_properties.slice(:summary_below, :summary_right, :show_outline_symbols, :apply_styles)) if summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      props = (@current_sheet_properties[:outline_properties] || {}).dup
      props[:summary_below] = summary_below unless summary_below.nil?
      props[:summary_right] = summary_right unless summary_right.nil?
      props[:show_outline_symbols] = show_outline_symbols unless show_outline_symbols.nil?
      props[:apply_styles] = apply_styles unless apply_styles.nil?
      props.merge!(validated)
      @current_sheet_properties[:outline_properties] = props
      @current_sheet_properties[:summary_below] = props[:summary_below] unless props[:summary_below].nil?
      @current_sheet_properties[:summary_right] = props[:summary_right] unless props[:summary_right].nil?
      nil
    end

    def _sheet_outline_properties=(opts)
      sheet if @current_sheet.nil?
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      _sheet_outline_properties(**validated)
      nil
    end

    #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> nil
    def _sheet_chart(type = nil, **options)
      sheet if @current_sheet.nil?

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
      @current_charts << options
      nil
    end

    def _sheet_hyperlink(cell, url = nil, display: nil, tooltip: nil, location: nil)
      DslHelpers.validate_cell_range!(cell, context: "hyperlink")
      sheet if @current_sheet.nil?
      if url.is_a?(Elements::Hyperlink)
        eff_url = url.url
        eff_location = url.location || location
        DslHelpers.validate_hyperlink_target!(eff_url, eff_location)
        link = { cell: cell }
        link[:url] = eff_url if eff_url
        link[:display] = url.display || display if url.display || display
        link[:tooltip] = url.tooltip || tooltip if url.tooltip || tooltip
        link[:location] = eff_location if eff_location
        @current_hyperlinks << link
        return
      end
      DslHelpers.validate_hyperlink_target!(url, location)
      link = { cell: cell }
      link[:url] = url if url
      link[:display] = display if display
      link[:tooltip] = tooltip if tooltip
      link[:location] = location if location
      @current_hyperlinks << link
      nil
    end

    def _sheet_auto_filter
      ensure_sheet_started!
      @current_auto_filter
    end

    def _sheet_auto_filter=(range)
      ensure_sheet_started!
      @current_auto_filter = range.nil? ? nil : DslHelpers.validate_cell_range!(range, context: "auto_filter")
    end

    def _sheet_filter_column(col_id, filter)
      sheet if @current_sheet.nil?
      col_id = Elements::Cell._column_index(col_id) if col_id.is_a?(String) || col_id.is_a?(Symbol)
      # An Array of values, or one value, is the shorthand for a discrete filter. It takes the
      # way of a built worksheet, so that both write the same.
      filter = Elements::FilterColumn.new(column_id: col_id, filters: filter.is_a?(Array) ? filter : [filter.to_s]).to_spec unless filter.is_a?(Hash)
      @current_filter_columns[col_id] = filter
      nil
    end

    def _sheet_sort_state(ref = nil, sort_conditions = nil, case_sensitive: false, sort_method: nil, **opts)
      sheet if @current_sheet.nil?
      if ref.nil? && sort_conditions.nil?
        DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState") unless opts.empty?
        return @current_sort_state ? Elements::SortState.new(**@current_sort_state) : nil
      end

      validated = DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState")
      DslHelpers.validate_sort_state_refs!(ref || validated[:ref], sort_conditions || validated[:sort_conditions] || validated[:conditions])
      entry = { ref: ref, sort_conditions: sort_conditions }
      entry[:case_sensitive] = true if case_sensitive
      entry[:sort_method] = Elements::Enums.normalize_input!(:sort_method, sort_method, name: :sort_method) if sort_method
      DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
      merged = entry.merge(validated)
      merged.delete(:case_sensitive) unless merged[:case_sensitive]
      @current_sort_state = merged
      nil
    end

    def _sheet_sort_state=(opts)
      sheet if @current_sheet.nil?
      if opts.nil?
        @current_sort_state = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::SORT_STATE_KEYS, context: "Xlsxrb::Elements::SortState")
        DslHelpers.validate_sort_state_refs!(validated[:ref], validated[:sort_conditions] || validated[:conditions])
        DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
        validated.delete(:case_sensitive) unless validated[:case_sensitive]
        @current_sort_state = validated
      end
      nil
    end

    def _sheet_data_validation(sqref = nil, **opts, &)
      sheet if @current_sheet.nil?
      normalized_list = DslHelpers.normalize_data_validation(sqref, **opts, &)
      @current_data_validations.concat(normalized_list)
      nil
    end

    def _sheet_conditional_format(sqref = nil, **opts, &)
      sheet if @current_sheet.nil?
      normalized_list = DslHelpers.normalize_conditional_format(sqref, **opts, &)
      @current_conditional_formats.concat(normalized_list)
      nil
    end

    #: (?String? ref, ?columns: untyped, ?name: String?, ?display_name: String?, ?style: String?, **untyped opts) ?{ (TableBuilder) -> void } -> nil
    def _sheet_table(ref = nil, columns: nil, name: nil, display_name: nil, style: nil, **opts)
      sheet if @current_sheet.nil?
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
          if (prev_tbl = @current_table_index.find_overlap(bounds))
            raise ArgumentError, "Overlapping table ranges: #{prev_tbl} and #{tbl[:ref]}"
          end
          if (hit_merge = @current_merge_index.find_overlap(bounds))
            raise ArgumentError, "Table range #{tbl[:ref]} overlaps merged cell range #{hit_merge}"
          end

          @current_table_index.add(tbl[:ref], bounds)
        end
        DslHelpers.register_table_names!(tbl, @seen_table_names, @seen_table_display_names)
      end
      @current_tables << tbl
      nil
    end

    def _sheet_pivot_table(source_ref, row_fields:, data_fields:, column_fields: nil, ref: nil, name: nil, field_names: nil, items: nil, **opts)
      entry = DslHelpers.normalize_pivot_table_options(
        source_ref,
        row_fields: row_fields, data_fields: data_fields, column_fields: column_fields,
        ref: ref, name: name, field_names: field_names, items: items, **opts
      )
      sheet if @current_sheet.nil?
      @current_pivot_tables ||= []
      @current_pivot_tables << entry
    end

    def _sheet_comment(cell, text, author: "Author", visible: false,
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
      sheet if @current_sheet.nil?
      @current_comments << cm
      nil
    end

    def _sheet_threaded_comment(cell, text, author: "Author", created_at: nil, id: nil, parent_id: nil, resolved: false, author_id: nil, provider_id: nil)
      ref_str = DslHelpers.validate_cell_ref!(cell, context: "threaded_comment")
      sheet if @current_sheet.nil?
      formatted_ts = case created_at
                     when nil then Time.now.utc.strftime("%Y-%m-%dT%H:%M:%SZ")
                     when Time then created_at.getutc.strftime("%Y-%m-%dT%H:%M:%SZ")
                     else created_at
                     end
      @current_threaded_comments << {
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
      nil
    end

    def _sheet_sparkline_group(sparklines:, type: nil, **opts)
      sheet if @current_sheet.nil?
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
      @current_sparkline_groups << group
      nil
    end

    def _sheet_merge(range)
      sheet if @current_sheet.nil?
      canonical = DslHelpers.normalize_merge_range(range, strict_excel_mode: @strict_excel_mode)
      if @strict_excel_mode
        bounds = DslHelpers.parse_merge_bounds(canonical)
        if bounds && (hit_tbl = @current_table_index.find_overlap(bounds))
          raise ArgumentError, "Merged cell range #{canonical} overlaps table range #{hit_tbl}"
        end

        @current_merge_index.check_and_add!(canonical, bounds)
        @current_merge_cells << canonical
      else
        @current_merge_cells << canonical unless @current_merge_cells.include?(canonical)
      end
      nil
    end

    def _sheet_freeze_pane(row: nil, column: nil, top_left_cell: nil, active_pane: nil)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("freeze_pane") unless row.nil? && column.nil? && top_left_cell.nil? && active_pane.nil?
      if row.nil? && column.nil? && top_left_cell.nil? && active_pane.nil?
        return @current_freeze_pane ? Elements::FreezePane.new(**@current_freeze_pane) : nil
      end

      DslHelpers.validate_cell_ref!(top_left_cell, context: "freeze_pane top_left_cell") unless top_left_cell.nil?
      r = row || 0
      col_val = column ? Elements::Cell._column_index(column) : 0
      default_top_left = "#{Elements::Cell._column_letter(col_val)}#{r + 1}"
      default_active = if col_val.positive? && r.positive?
                         :bottom_right
                       elsif col_val.positive?
                         :top_right
                       else
                         :bottom_left
                       end
      entry = {
        row: r,
        column: col_val,
        top_left_cell: top_left_cell || default_top_left,
        active_pane: active_pane ? Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) : default_active
      }
      @current_freeze_pane = entry
      nil
    end

    def _sheet_freeze_pane=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("freeze_pane=")
      if opts.nil?
        @current_freeze_pane = nil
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
        @current_freeze_pane = {
          row: r,
          column: c,
          top_left_cell: h[:top_left_cell] || default_top_left,
          active_pane: h[:active_pane] || default_active
        }
      end
      nil
    end

    def _sheet_split_pane(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("split_pane") unless x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
      if x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
        return @current_split_pane ? Elements::SplitPane.new(**@current_split_pane) : nil
      end

      DslHelpers.validate_cell_ref!(top_left_cell, context: "split_pane top_left_cell") unless top_left_cell.nil?
      entry = { x_split: x_split || 0, y_split: y_split || 0, top_left_cell: top_left_cell, state: :split }
      entry[:active_pane] = Elements::Enums.normalize_input!(:pane, active_pane, name: :active_pane) if active_pane
      @current_split_pane = entry
      nil
    end

    def _sheet_split_pane=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("split_pane=")
      if opts.nil?
        @current_split_pane = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        DslHelpers.validate_enum_fields!(h, DslHelpers::PANE_ENUMS)
        DslHelpers.validate_cell_ref!(h[:top_left_cell], context: "split_pane top_left_cell") unless h[:top_left_cell].nil?
        entry = { x_split: h[:x_split] || 0, y_split: h[:y_split] || 0, top_left_cell: h[:top_left_cell], state: h[:state] || :split }
        entry[:active_pane] = h[:active_pane] if h[:active_pane]
        @current_split_pane = entry
      end
      nil
    end

    def _sheet_selection(active_cell = nil, sqref: nil, pane: nil)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("selection") unless active_cell.nil? && sqref.nil? && pane.nil?
      if active_cell.nil? && sqref.nil? && pane.nil?
        return nil if @current_selection.nil?
        return @current_selection.map { |s| Elements::Selection.new(**s) } if @current_selection.is_a?(Array)

        return Elements::Selection.new(**@current_selection)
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
      @current_selection = sel
      nil
    end

    def _sheet_selection=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("selection=")
      @current_selection = if opts.nil?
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

    def _sheet_page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      sheet if @current_sheet.nil?
      if left.nil? && right.nil? && top.nil? && bottom.nil? && header.nil? && footer.nil?
        return @current_page_margins ? Elements::PageMargins.new(**@current_page_margins) : nil
      end

      @current_page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(
        DslHelpers.normalize_page_margins(
          left: left, right: right, top: top, bottom: bottom, header: header, footer: footer
        )
      )
      nil
    end

    def _sheet_page_margins=(opts)
      sheet if @current_sheet.nil?
      if opts.nil?
        @current_page_margins = nil
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        @current_page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(DslHelpers.normalize_page_margins(**h))
      end
      nil
    end

    def _sheet_page_setup(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("page_setup with fit_to_width or fit_to_height") if opts.key?(:fit_to_width) || opts.key?(:fit_to_height)
      return Elements::PageSetup.new(**@current_page_setup) if opts.empty?

      validated = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::PageSetup, opts), DslHelpers::PAGE_SETUP_ENUMS)
      @current_page_setup.merge!(validated)
      @current_sheet_properties[:fit_to_page] = true if (validated.key?(:fit_to_width) || validated.key?(:fit_to_height)) && !@current_sheet_properties.key?(:fit_to_page)
      nil
    end

    def _sheet_page_setup=(opts)
      sheet if @current_sheet.nil?
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @current_page_setup = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::PageSetup, h), DslHelpers::PAGE_SETUP_ENUMS)
      nil
    end

    def _sheet_header_footer(**opts)
      sheet if @current_sheet.nil?
      return Elements::HeaderFooter.new(**@current_header_footer) if opts.empty?

      @current_header_footer.merge!(DslHelpers.validate_strict_keywords(Elements::HeaderFooter, opts))
      nil
    end

    def _sheet_header_footer=(opts)
      sheet if @current_sheet.nil?
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @current_header_footer = DslHelpers.validate_strict_keywords(Elements::HeaderFooter, h)
      nil
    end

    def _sheet_print_options(**opts)
      sheet if @current_sheet.nil?
      return Elements::PrintOptions.new(**@current_print_options) if opts.empty?

      @current_print_options.merge!(DslHelpers.validate_strict_keywords(Elements::PrintOptions, opts))
      nil
    end

    def _sheet_print_options=(opts)
      sheet if @current_sheet.nil?
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @current_print_options = DslHelpers.validate_strict_keywords(Elements::PrintOptions, h)
      nil
    end

    def _sheet_sheet_protection(**opts)
      sheet if @current_sheet.nil?
      if opts.empty?
        @current_sheet_protection ? Elements::SheetProtection.new(**@current_sheet_protection) : nil
      else
        @current_sheet_protection = DslHelpers.normalize_protection_options(opts, element_class: Elements::SheetProtection)
        nil
      end
    end

    def _sheet_sheet_protection=(opts)
      sheet if @current_sheet.nil?
      if opts.nil? || opts == false
        @current_sheet_protection = nil
      elsif opts == true
        @current_sheet_protection = DslHelpers.normalize_protection_options({ sheet: true }, element_class: Elements::SheetProtection)
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        @current_sheet_protection = DslHelpers.normalize_protection_options(h, element_class: Elements::SheetProtection)
      end
      nil
    end

    def _sheet_image(file_data, extension: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 10, **opts)
      bytes = DslHelpers.read_image_bytes(file_data, context: "image")
      final_ext, _mime = DslHelpers.normalize_image_format(bytes, extension: extension, context: "image")
      opts = opts.empty? ? {} : DslHelpers.validate_enum_fields!(DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::IMAGE_KEYS, context: "image", aliases: { ext: :extension }), { edit_as: :edit_as })
      opts[:line_color] = DslHelpers.normalize_drawing_color!(opts[:line_color], context: "image line_color") if opts.key?(:line_color)
      fc = from_column || 0
      tc = to_column || 5
      sheet if @current_sheet.nil?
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
      @current_images << img
      nil
    end

    def _sheet_background_image
      sheet if @current_sheet.nil?
      return nil unless @current_background_image

      @current_background_image.is_a?(Elements::BackgroundImage) ? @current_background_image : Elements::BackgroundImage.new(**@current_background_image)
    end

    def _sheet_background_image=(val)
      sheet if @current_sheet.nil?
      if val.nil?
        @current_background_image = nil
        return
      end

      data = val
      inferred_ext = nil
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

      @current_background_image = Elements::BackgroundImage.new(
        data: bytes,
        extension: final_ext,
        path: "background.#{final_ext}",
        content_type: mime
      )
      val
    end

    def _sheet_header_footer_image(data, position: :left_header, extension: nil)
      normalized = DslHelpers.normalize_header_footer_image(data, position: position, extension: extension)
      sheet if @current_sheet.nil?
      @current_header_footer_images << normalized
      nil
    end

    def _sheet_shape(preset: :rect, text: nil, from_column: nil, from_row: 0, to_column: nil, to_row: 5, **opts)
      preset = Elements::Enums.normalize_input!(:shape_preset, preset, name: :preset) ||
               raise(ArgumentError, "Invalid preset: nil (expected a canonical Symbol)")
      opts = opts.empty? ? {} : DslHelpers.normalize_shape_colors!(DslHelpers.validate_enum_fields!(DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::SHAPE_KEYS, context: "shape"), { edit_as: :edit_as }))
      fc = from_column || 0
      tc = to_column || 5
      sheet if @current_sheet.nil?
      shape_data = {
        preset: preset, text: text,
        from_column: fc, from_row: from_row, to_column: tc, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0
      }
      shape_data[:name] = opts.delete(:name) || "Shape #{@current_shapes.size + 1}"
      shape_data.merge!(opts)
      DslHelpers.validate_drawing_anchor!(
        from_column: shape_data[:from_column], from_row: shape_data[:from_row],
        to_column: shape_data[:to_column], to_row: shape_data[:to_row],
        from_column_offset: shape_data[:from_column_offset], from_row_offset: shape_data[:from_row_offset],
        to_column_offset: shape_data[:to_column_offset], to_row_offset: shape_data[:to_row_offset],
        context: "shape"
      )
      @current_shapes << shape_data
      nil
    end

    def _sheet_state
      sheet if @current_sheet.nil?
      @current_sheet_state || :visible
    end

    def _sheet_state=(new_state)
      sheet if @current_sheet.nil?
      @current_sheet_state = Elements::Enums.normalize_input!(:sheet_state, new_state, name: :state) ||
                             raise(ArgumentError, "Invalid sheet state: nil (expected :visible, :hidden, or :very_hidden)")
    end

    def _sheet_tab_color
      sheet if @current_sheet.nil?
      @current_sheet_properties[:tab_color]
    end

    def _sheet_tab_color=(spec)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("tab_color=")
      @current_sheet_properties[:tab_color] = DslHelpers.normalize_tab_color(spec)
    end

    def _sheet_sheet_properties(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_properties") unless opts.empty?
      return Elements::SheetProperties.new(**@current_sheet_properties) if opts.empty?

      validated = DslHelpers.normalize_sheet_properties_options(opts)
      @current_sheet_properties.merge!(validated)
      @current_sheet_properties[:page_setup_properties] = (@current_sheet_properties[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      nil
    end

    def _sheet_sheet_properties=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_properties=")
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      validated = DslHelpers.normalize_sheet_properties_options(h)
      validated[:page_setup_properties] = (validated[:page_setup_properties] || {}).merge(fit_to_page: true) if validated[:fit_to_page] && !validated.key?(:page_setup_properties)
      @current_sheet_properties = validated
      nil
    end

    def _sheet_sheet_view(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_view") unless opts.empty?
      return Elements::SheetView.new(**@current_sheet_view) if opts.empty?

      @current_sheet_view.merge!(DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::SheetView, opts), DslHelpers::SHEET_VIEW_ENUMS))
      nil
    end

    def _sheet_sheet_view=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_view=")
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @current_sheet_view = DslHelpers.validate_enum_fields!(DslHelpers.validate_strict_keywords(Elements::SheetView, h), DslHelpers::SHEET_VIEW_ENUMS)
      nil
    end

    def _sheet_sheet_format(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_format") unless opts.empty?
      return Elements::SheetFormat.new(**@current_sheet_format) if opts.empty?

      @current_sheet_format.merge!(DslHelpers.validate_strict_keywords(Elements::SheetFormat, opts))
      nil
    end

    def _sheet_sheet_format=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_format=")
      h = opts.respond_to?(:to_h) ? opts.to_h : (opts || {})
      @current_sheet_format = DslHelpers.validate_strict_keywords(Elements::SheetFormat, h)
      nil
    end

    def _sheet_row_break(row_index)
      sheet if @current_sheet.nil?
      @current_row_breaks << { id: row_index, max: 16_383, manual: true }
      nil
    end

    def _sheet_column_break(col)
      col_index = Elements::Cell._column_index(col)
      sheet if @current_sheet.nil?
      @current_col_breaks << { id: col_index, max: 1_048_575, manual: true }
      nil
    end

    def _sheet_protected_range(name, sqref, password: nil, **opts)
      sheet if @current_sheet.nil?
      entry = { name: name.to_s, sqref: DslHelpers.validate_sqref!(sqref, context: "protected_range") }
      entry[:password] = password if password
      entry.merge!(opts) unless opts.empty?
      @current_protected_ranges << DslHelpers.normalize_protection_options(entry, element_class: Elements::ProtectedRange)
      nil
    end

    def _sheet_cell_watch(ref)
      sheet if @current_sheet.nil?
      @current_cell_watches << DslHelpers.validate_cell_ref!(ref, context: "cell_watch")
      nil
    end

    def _sheet_ignored_error(sqref, **opts)
      sheet if @current_sheet.nil?
      @current_ignored_errors << DslHelpers.validate_strict_keywords(Elements::IgnoredError, opts.merge(sqref: DslHelpers.validate_sqref!(sqref, context: "ignored_error")))
      nil
    end

    def _sheet_ignored_errors
      @current_ignored_errors.map { |ie| ie.is_a?(Elements::IgnoredError) ? ie : Elements::IgnoredError.new(**ie) }.freeze
    end

    def _sheet_phonetic_properties
      sheet if @current_sheet.nil?
      return nil unless @current_phonetic_properties

      @current_phonetic_properties.is_a?(Elements::PhoneticProperties) ? @current_phonetic_properties : Elements::PhoneticProperties.new(**@current_phonetic_properties)
    end

    def _sheet_phonetic_properties=(spec)
      sheet if @current_sheet.nil?
      if spec.nil?
        @current_phonetic_properties = nil
      else
        props = if spec.is_a?(Hash)
                  spec.dup
                elsif spec.is_a?(Integer)
                  { font_id: spec }
                else
                  {}
                end
        @current_phonetic_properties = WorksheetBuilder.normalize_phonetic_properties(props)
      end
      spec
    end

    def _sheet_fit_to_page?
      sheet if @current_sheet.nil?
      @current_sheet_properties[:fit_to_page] ? true : false
    end

    def _sheet_fit_to_page=(enabled)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("fit_to_page=")
      val = enabled ? true : false
      @current_sheet_properties[:fit_to_page] = val
      if val
        @current_sheet_properties[:page_setup_properties] = (@current_sheet_properties[:page_setup_properties] || {}).merge(fit_to_page: true)
      elsif @current_sheet_properties[:page_setup_properties].is_a?(Hash)
        @current_sheet_properties[:page_setup_properties] = @current_sheet_properties[:page_setup_properties].merge(fit_to_page: false)
      end
      val
    end

    def _sheet_sheet_calc_properties(**opts)
      sheet if @current_sheet.nil?
      return @current_sheet_calc_pr && Elements::SheetCalcProperties.new(**@current_sheet_calc_pr) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::SheetCalcProperties, opts)
      @current_sheet_calc_pr = (@current_sheet_calc_pr || {}).merge(validated)
      nil
    end

    def _sheet_sheet_calc_properties=(spec)
      sheet if @current_sheet.nil?
      @current_sheet_calc_pr = if spec.nil?
                                 nil
                               else
                                 DslHelpers.validate_strict_keywords(Elements::SheetCalcProperties, spec.to_h)
                               end
      spec
    end

    # Raises ArgumentError for any cell style name that has not been defined.
    #: (untyped cell_styles) -> void
    def check_style_names!(cell_styles)
      if cell_styles.is_a?(Array)
        cell_styles.each { |name| check_style_name!(name) }
      else
        check_style_name!(cell_styles)
      end
    end

    # Raises ArgumentError if +name+ is a style name that has not been defined. Defined
    # names return before DslHelpers.check_style_name!, whose Symbol#to_s allocates a
    # String for every styled cell.
    #: (untyped name) -> void
    def check_style_name!(name)
      return if name.is_a?(Symbol) ? @style_name_to_id.key?(name.name) : name.is_a?(String) && @style_name_to_id.key?(name)

      DslHelpers.check_style_name!(name, @style_name_to_id)
    end

    # Raises when a setting that StreamWriter writes at the start of the sheet comes after
    # rows (or skipped rows) of the sheet, where it could no longer be written (ADR 0010).
    #: (String name) -> void
    def check_sheet_setting_before_rows!(name)
      return unless @current_row_index.positive?

      raise Error, "#{name} cannot be called after rows of sheet '#{@current_sheet}' are written: StreamWriter writes this " \
                   "setting at the start of the sheet. Call it before the first row."
    end

    # Raises when +date1904+ differs from the date system of the sheets that are already started.
    #: (untyped date1904) -> void
    def check_date1904_before_sheets!(date1904)
      return if (date1904 ? true : false) == (@workbook_properties[:date1904] ? true : false)
      return if @sheets.empty? && @current_sheet.nil?

      raise Error, "date1904 cannot be changed after a sheet is started: the dates already written are serials of the other " \
                   "date system. Set workbook_properties(date1904:) before the first sheet."
    end

    # The style id for a Time-like value (see Ooxml::WorksheetWriter::TimeLike) in a cell
    # whose style id is style_id: the date-time variant of that style when the style has no
    # number format, as a Time in the same cell gets from with_date_style_variants, and
    # style_id otherwise. Called by the worksheet writer only for such values.
    #
    # column_index is given when the style comes from the column. The column keeps the id
    # its style name had when the column was styled, while with_date_style_variants uses
    # the current definition of that name, so the name is looked up by column and not by id.
    #: (Integer style_id, ?Integer? column_index) -> Integer
    def time_like_style_id(style_id, column_index = nil)
      column_style_name = column_index && @current_column_style_names[column_index]
      return @time_like_style_ids[column_style_name] ||= time_like_variant_id(column_style_name, style_id) if column_style_name

      @time_like_style_ids[style_id] ||= time_like_variant_id(@style_name_to_id.key(style_id), style_id)
    end

    #: (String? style_name, Integer style_id) -> Integer
    def time_like_variant_id(style_name, style_id)
      style_builder = style_name && @styles[style_name]
      return style_id if style_builder.nil?
      return @style_name_to_id.fetch(style_name, style_id) if style_builder.number_format

      variant_name = "#{style_name}__xlsxrb_time"
      unless @style_name_to_id.key?(variant_name)
        variant_builder = style_builder.with_number_format(variant_name, DslHelpers::TIME_NUMBER_FORMAT)
        @styles[variant_name] = variant_builder
        @style_name_to_id[variant_name] = variant_builder.register_with(@style_writer)
      end
      @style_name_to_id.fetch(variant_name)
    end

    # Gives Date and Time values whose named style has no number format a variant of that
    # style with the default date or time format, registered on first use. A value without
    # a cell style gets a variant of the style it inherits: the row style, or the column
    # style in a row without one.
    #: (Array[untyped] values, untyped cell_styles, untyped row_style) -> untyped
    def with_date_style_variants(values, cell_styles, row_style)
      # This runs for every styled row. any? with a class checks the values in C, which
      # costs less than the loop below for the rows without dates.
      return cell_styles unless values.any?(Date) || values.any?(Time)

      styles_for_cells = cell_styles.is_a?(Array) ? cell_styles : nil
      idx = -1
      last = values.size - 1
      while idx < last
        idx += 1
        value = values[idx]
        next unless value.is_a?(Date) || value.is_a?(Time)

        style_name = styles_for_cells ? styles_for_cells[idx] : cell_styles
        from_column = false
        if style_name.nil?
          if row_style.nil?
            style_name = @current_column_style_names[idx]
            from_column = !style_name.nil?
          else
            style_name = row_style
          end
        end
        next unless style_name.is_a?(String) || style_name.is_a?(Symbol)

        variant = DslHelpers.date_style_variant(value, style_name.to_s, @styles[style_name.to_s])
        target_style = if variant
                         variant_name, number_format = variant
                         unless @style_name_to_id.key?(variant_name)
                           variant_builder = @styles[style_name.to_s].with_number_format(variant_name, number_format)
                           @styles[variant_name] = variant_builder
                           @style_name_to_id[variant_name] = variant_builder.register_with(@style_writer)
                         end
                         variant_name
                       elsif from_column
                         style_name
                       end
        next unless target_style

        styles_for_cells ||= Array.new(values.size, cell_styles)
        styles_for_cells = styles_for_cells.dup if styles_for_cells.equal?(cell_styles)
        styles_for_cells[idx] = target_style
      end
      styles_for_cells || cell_styles
    end

    def ensure_sheet_started!
      sheet if @current_sheet.nil?
    end

    #: (String? range, ?sheet: String?) -> String?
    def set_print_area(range, sheet: nil)
      DslHelpers.validate_print_area!(range) unless range.nil?
      sheet_name = sheet || @current_sheet || "Sheet1"
      @current_print_area = range&.to_s if sheet_name == @current_sheet
      @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Area" && dn[:local_sheet_name] == sheet_name }
      if range
        value = "#{DslHelpers.quote_sheet_name(sheet_name)}!#{absolute_range(range)}"
        defined_name("_xlnm.Print_Area", value, sheet: sheet_name, scope: sheet_name)
      end
      range&.to_s
    end

    #: (sheet: String) -> String?
    def _sheet_print_area(sheet:)
      if sheet == @current_sheet
        @current_print_area
      else
        dn = @defined_names.find { |d| d[:name] == "_xlnm.Print_Area" && d[:local_sheet_name] == sheet }
        dn ? dn[:value].split("!", 2).last.tr("$", "") : nil
      end
    end

    #: (sheet: String, ?rows: (String | Integer | Range[Integer])?, ?columns: (String | Integer | Symbol | Range[untyped])?) -> (Elements::PrintTitles | nil)
    def _sheet_print_titles(sheet:, rows: nil, columns: nil)
      if rows.nil? && columns.nil?
        return nil unless @current_print_titles

        return Elements::PrintTitles.new(rows: @current_print_titles[:rows], columns: @current_print_titles[:columns])
      end

      c = DslHelpers.normalize_print_titles_columns(columns)
      r = DslHelpers.normalize_print_titles_rows(rows)
      prev = @current_print_titles
      r ||= prev[:rows] if prev
      c ||= prev[:columns] if prev
      @current_print_titles = { rows: r, columns: c }.compact
      quoted_sheet = DslHelpers.quote_sheet_name(sheet)
      parts = [] #: Array[String]
      parts << "#{quoted_sheet}!$#{c.sub(":", ":$")}" if c
      parts << "#{quoted_sheet}!$#{r.sub(":", ":$")}" if r
      @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet }
      defined_name("_xlnm.Print_Titles", parts.join(","), sheet: sheet, scope: sheet)
      nil
    end

    #: (sheet: String) -> void
    def _sheet_clear_print_titles(sheet:)
      @current_print_titles = nil
      @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet }
      nil
    end

    #: (untyped range) -> untyped
    def absolute_range(range)
      DslHelpers.absolute_range(range)
    end

    #: (untyped names, untyped sheets) -> untyped
    def resolve_defined_names(names, sheets)
      sheet_names = sheets.map { |s| s[:name] }
      names.map do |dn|
        resolved = dn.dup
        if dn[:local_sheet_name]
          target_key = DslHelpers.excel_name_key(dn[:local_sheet_name].to_s)
          idx = sheet_names.find_index { |n| DslHelpers.excel_name_key(n) == target_key }
          raise ArgumentError, "Defined name #{dn[:name].inspect} references unknown scope sheet #{dn[:local_sheet_name].inspect}" if idx.nil?

          resolved[:local_sheet_id] = idx
          resolved.delete(:local_sheet_name)
        end
        resolved
      end
    end

    #: () -> (nil | untyped)
    def flush_current_sheet
      return unless @current_sheet

      # Normalize conditional formatting rules and record dxfs in @dxfs
      unless @current_conditional_formats.empty?
        @dxfs ||= []
        @current_conditional_formats = @current_conditional_formats.map do |rule|
          next rule if rule[:dxf_id] || rule[:format_id]

          normalized = rule.dup
          dxf = normalized.delete(:dxf) || DslHelpers.extract_dxf_from_rule!(normalized)
          next normalized if dxf.nil? || dxf.empty?

          dxf_id = @dxfs.index(dxf)
          unless dxf_id
            @dxfs << dxf
            dxf_id = @dxfs.size - 1
          end
          normalized[:dxf_id] = dxf_id
          normalized
        end
      end

      start_sheet_entry unless @sheet_entry_started

      sheet_data = {
        name: @current_sheet,
        state: @current_sheet_state || :visible,
        columns: @current_columns,
        charts: @current_charts,
        hyperlinks: @current_hyperlinks,
        auto_filter: @current_auto_filter,
        filter_columns: @current_filter_columns,
        sort_state: @current_sort_state,
        data_validations: @current_data_validations,
        conditional_formats: @current_conditional_formats,
        tables: @current_tables,
        pivot_tables: @current_pivot_tables,
        sparkline_groups: @current_sparkline_groups,
        comments: @current_comments,
        threaded_comments: @current_threaded_comments,
        merge_cells: @current_merge_cells,
        freeze_pane: @current_freeze_pane,
        split_pane: @current_split_pane,
        selection: @current_selection,
        page_margins: @current_page_margins,
        page_setup: @current_page_setup,
        header_footer: @current_header_footer,
        print_options: @current_print_options,
        sheet_protection: @current_sheet_protection,
        images: @current_images,
        shapes: @current_shapes,
        sheet_properties: @current_sheet_properties,
        sheet_format: @current_sheet_format,
        sheet_view: @current_sheet_view,
        row_breaks: @current_row_breaks,
        column_breaks: @current_col_breaks,
        protected_ranges: @current_protected_ranges,
        cell_watches: @current_cell_watches,
        ignored_errors: @current_ignored_errors,
        phonetic_properties: @current_phonetic_properties,
        sheet_calc_pr: @current_sheet_calc_pr,
        background_image: @current_background_image,
        header_footer_images: @current_header_footer_images
      }
      sheet_data[:cells] = @current_cells if @current_cells && !@current_cells.empty?
      @current_cells = nil

      # One writer for all sheets, so that drawing, comment, table, and pivot part numbers
      # continue across sheets as write_package_parts numbers the parts.
      @auxiliary_writer ||= Ooxml::WorkbookWriter.new(sheets: [])
      info = @auxiliary_writer.prepare_sheet_auxiliary(sheet_data, @current_sheet_index - 1)

      @current_row_writer.finish(
        drawing_rid: info[:drawing_rid],
        picture_rid: info[:picture_rid],
        sheet_protection: @current_sheet_protection,
        protected_ranges: @current_protected_ranges.empty? ? nil : @current_protected_ranges,
        auto_filter: @current_auto_filter,
        filter_columns: @current_filter_columns.empty? ? nil : @current_filter_columns,
        sort_state: @current_sort_state,
        merge_cells: @current_merge_cells.empty? ? nil : @current_merge_cells,
        conditional_formats: @current_conditional_formats.empty? ? nil : @current_conditional_formats,
        data_validations: @current_data_validations.empty? ? nil : @current_data_validations,
        hyperlinks: info[:enriched_hyperlinks].empty? ? nil : info[:enriched_hyperlinks],
        print_options: @current_print_options.empty? ? nil : @current_print_options,
        page_margins: @current_page_margins,
        page_setup: @current_page_setup.empty? ? nil : @current_page_setup,
        header_footer: @current_header_footer.empty? ? nil : @current_header_footer,
        row_breaks: @current_row_breaks.empty? ? nil : @current_row_breaks,
        column_breaks: @current_col_breaks.empty? ? nil : @current_col_breaks,
        cell_watches: @current_cell_watches.empty? ? nil : @current_cell_watches,
        ignored_errors: @current_ignored_errors.empty? ? nil : @current_ignored_errors,
        phonetic_pr: @current_phonetic_properties,
        sheet_calc_pr: @current_sheet_calc_pr,
        tables: @current_tables.empty? ? nil : @current_tables,
        table_start_rid: info[:table_start_rid],
        legacy_drawing_rid: info[:vml_rid],
        legacy_drawing_hf_rid: info[:vml_hf_rid],
        sparkline_groups: @current_sparkline_groups.empty? ? nil : @current_sparkline_groups
      )

      @zip.finish_entry
      @sheets << sheet_data

      @current_sheet = nil
      @current_row_writer = nil
      @sheet_entry_started = false
    end
  end
end
