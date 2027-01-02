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
  # Once the writer is closed, which {Xlsxrb.write} does when its block has ended, every method
  # that configures the workbook or writes to it raises {Xlsxrb::Error}; the methods that only
  # report its state, such as {#sheet_names} and the getters called without arguments, still work.
  #
  # @api public
  class StreamWriter
    OMITTED = Object.new.freeze
    # The styles a Date and a Time are written with when they have no style of their own.
    DEFAULT_DATE_STYLES = { "__xlsxrb_date" => DslHelpers::DATE_NUMBER_FORMAT, "__xlsxrb_time" => DslHelpers::TIME_NUMBER_FORMAT }.freeze
    private_constant :OMITTED, :DEFAULT_DATE_STYLES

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
    # @rbs %a{rbs:test:skip}
    #: () -> Hash[String, StyleBuilder]
    def styles
      Deprecation.warn_internal("StreamWriter#styles")
      @styles
    end

    # How many rows of a sheet are held to check the headers of its tables.
    HELD_ROWS = 16
    # How many styles the cell styles of rows that are held have together.
    HELD_CELL_STYLES = 65_536
    private_constant :HELD_ROWS, :HELD_CELL_STYLES

    # Initializes a streaming writer context.
    #
    # @param target [String, Pathname, IO, StringIO] Destination file path or writable IO stream.
    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel specification limits.
    # @param default_font [String, Hash, Elements::Font, nil] Optional default font name, options Hash (e.g. `{ name: "Arial", size: 12 }`), or {Elements::Font}.
    # @param shared_strings [Boolean] Whether to intern strings into a shared strings table (`xl/sharedStrings.xml`).
    #   The memory it takes has a fixed limit, whatever the number of strings; large tables go to a temporary file
    #   unless the target is a StringIO. When set to `false`, strings are written directly as inline strings
    #   (`<c t="inlineStr">`), which takes other programs longer to read.
    #   See docs/adr/0055-streamed-shared-strings-are-held-in-bounded-memory.md.
    # @param compression_level [Integer, nil] ZIP deflate compression level (0..9, or Zlib::DEFAULT_COMPRESSION
    #   for zlib's level 6). Defaults to {Xlsxrb::DEFAULT_COMPRESSION_LEVEL}. Higher levels write smaller files more slowly;
    #   level 0 stores entries without compression. See docs/adr/0009-default-zip-compression-level.md.
    # @param compression_threads [Integer, nil] How many threads are made for compression besides that of the caller; 0
    #   makes none. Defaults to {Xlsxrb::DEFAULT_COMPRESSION_THREADS}. See {Xlsxrb.write}.
    #: (String | Pathname | IO | StringIO | _Writable target, ?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?, ?shared_strings: bool, ?compression_level: Integer | nil, ?compression_threads: Integer | nil) -> void
    def initialize(target, strict_excel_mode: true, default_font: nil, shared_strings: true, compression_level: DEFAULT_COMPRESSION_LEVEL, compression_threads: DEFAULT_COMPRESSION_THREADS)
      target = target.to_s if defined?(Pathname) && target.is_a?(Pathname)
      @target = target
      DslHelpers.check_flag("strict_excel_mode", strict_excel_mode)
      DslHelpers.check_flag("shared_strings", shared_strings)
      @strict_excel_mode = strict_excel_mode
      @format_indexes = [] #: Array[[String, untyped]]
      # The largest style index that is given, which the workbook must have.
      @last_style_index = -1
      @shared_strings = shared_strings ? true : false
      @compression_level = compression_level || DEFAULT_COMPRESSION_LEVEL
      @io = target.is_a?(String) ? File.open(target, "wb") : target
      @owns_io = target.is_a?(String)
      @zip = Ooxml::ZipWriter.new(@io, compression_level: @compression_level, compression_threads: compression_threads)
      @closed = false
      # What is held in memory for the target, such as a workbook to encrypt, is not written to a file for the texts.
      @shared_strings_writer = (Ooxml::SharedStringsWriter.new(deflater: @zip.deflater, temporary_file: !@io.is_a?(StringIO)) if @shared_strings)
      @sheets = []
      @held_sheets = {} #: Hash[String, [Hash[Integer, Array[untyped]], Integer]]
      @sheet_proxies = {} # sheet name => the WorksheetProxy that sheet and [] return
      @current_sheet = nil
      @current_sheet_index = 0
      @current_row_index = 0
      @sheet_entry_started = false
      @current_row_writer = nil
      @dynamic_formulas = false
      @current_columns = []
      @current_column_style_names = {} # column index => style name, for date style variants
      @current_charts = []
      @current_hyperlinks = []
      @current_auto_filter = nil
      @current_filter_columns = {} #: Hash[Integer | String, untyped]
      @current_sort_state = nil
      @current_data_validations = []
      @current_conditional_formats = []
      @current_tables = []
      @current_checked_rows = {}
      @current_held_rows = {}
      @current_last_index = nil
      @current_last_values = nil
      @seen_table_names = {}
      @seen_table_display_names = {}
      @current_pivot_tables = []
      @current_sparkline_groups = []
      @current_comments = []
      @current_commented_cells = {}
      @current_threads = {}
      @current_linked_cells = {}
      @current_threaded_comments = []
      @current_merge_cells = []
      @current_merge_index = DslHelpers::MergeRangeIndex.new
      @current_table_index = DslHelpers::MergeRangeIndex.new
      @current_freeze_pane = nil
      @current_split_pane = nil
      @current_settings = DslHelpers::Settings.new # The settings given for the sheet so far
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
      @current_protected_names = Set.new #: Set[String]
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
      default_font = DslHelpers.given_default_font(default_font)
      ExcelInput.check_default_font(default_font) if strict_excel_mode
      @style_writer = Ooxml::Writer.new(default_font: default_font)
      # The styles of a Date and of a Time that have no style of their own are registered when the row
      # writer first asks for one, so a workbook without dates has the styles a built one has.
      @style_name_to_id = Hash.new { |_ids, name| register_default_date_style(name) }
      @named_xf_ids = {} #: Hash[String, Integer]
      @has_named_cell_styles = false
      @checked_cell_styles = nil # The cell styles of the last row that has some, see checked_cell_styles.
      @held_cell_styles = {} #: Hash[Array[untyped], Array[untyped]]
      @held_cell_styles_size = 0
      # The row that is written, until the styles of its dates are registered, see register_date_styles.
      @dated_values = nil
      @dated_cell_styles = nil
      @dated_row_style = nil
      # Workbook-level settings
      @defined_names = []
      @defined_name_keys = {} #: Hash[[String, (String | Integer)?], bool]
      @sheet_name_keys = {} #: Hash[String, bool]
      @settings = DslHelpers::Settings.new # The settings given for the workbook so far
      @core_properties = {}
      @app_properties = {}
      @custom_properties = {} #: Hash[String, Elements::CustomProperty]
      @custom_property_names = {} #: Hash[String, String]
      @workbook_protection = nil
      @workbook_properties = { update_links: :never }
      @workbook_view = {}
      @calculation_properties = {}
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
      check_open!
      DslHelpers.check_sheet_index!("active_sheet=", value)
      @active_sheet = Elements.frozen_value(value)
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
      check_open!
      DslHelpers.check_sheet_index!("first_sheet=", value)
      @first_sheet = Elements.frozen_value(value)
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
      check_open!
      DslHelpers.check_attribute_value(Elements::WorkbookView, :show_sheet_tabs, visible)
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
      check_open!
      ExcelInput.check_tab_ratio(ratio) if @strict_excel_mode
      DslHelpers.check_attribute_value(Elements::WorkbookView, :tab_ratio, ratio) unless ratio.is_a?(Integer) && ratio.positive?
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

      check_open!
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, opts)
      ExcelInput.check_length("The code_name of a workbook", :code_name, validated[:code_name]) if @strict_excel_mode
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      check_date1904_before_sheets!(validated.fetch(:date1904, @workbook_properties[:date1904]))
      @settings.called(:workbook_properties)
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
      check_open!
      h = DslHelpers.given_options("workbook_properties=", props)
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, h)
      ExcelInput.check_length("The code_name of a workbook", :code_name, validated[:code_name]) if @strict_excel_mode
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      check_date1904_before_sheets!(validated[:date1904])
      @workbook_properties = validated
      @settings.assigned(:workbook_properties, props)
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

      check_open!
      validated = DslHelpers.workbook_view_keywords(opts)
      @settings.called(:workbook_view)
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
      check_open!
      h = DslHelpers.given_options("workbook_view=", view)
      validated = DslHelpers.workbook_view_keywords(h)
      @workbook_view = validated
      @active_sheet = @workbook_view[:active_sheet_index]
      @first_sheet = @workbook_view[:first_sheet_index]
      @settings.assigned(:workbook_view, view)
      nil
    end

    # Configures or queries workbook calculation properties (<calcPr>).
    #
    # When called with no arguments, returns the {Elements::CalculationProperties} value object.
    # When called with keyword options, configures calculation properties and returns nil.
    #
    # @param opts [Hash] Workbook calculation properties map.
    # @return [Elements::CalculationProperties, void]
    # @api public
    #: () -> Elements::CalculationProperties
    #: (**untyped opts) -> void
    def calculation_properties(**opts)
      return Elements::CalculationProperties.new(**@calculation_properties) if opts.empty?

      check_open!
      validated = DslHelpers.validate_strict_keywords(Elements::CalculationProperties, opts)
      @settings.called(:calculation_properties)
      @calculation_properties.merge!(validated)
      nil
    end

    # Sets workbook calculation properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @api public
    #: (untyped props) -> void
    def calculation_properties=(props)
      check_open!
      props = DslHelpers.given_options("calculation_properties=", props) unless props.is_a?(Elements::CalculationProperties)
      @calculation_properties = DslHelpers.validate_strict_keywords(Elements::CalculationProperties, props)
      @settings.assigned(:calculation_properties, props)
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
      style_name = DslHelpers.given_name("the name of a style", name)
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      ExcelInput.check_style(style_builder) if @strict_excel_mode
      DslHelpers.check_replaced_style(style_name, @styles[style_name], style_builder)
      @styles[style_name] = style_builder

      # Register immediately with low-level style writer
      @style_name_to_id[style_name] = style_builder.register_with(@style_writer)
      # Date and time variants of an earlier definition do not apply to this one.
      @style_name_to_id.delete("#{style_name}__xlsxrb_date")
      @style_name_to_id.delete("#{style_name}__xlsxrb_time")
      # Column styles of the current sheet that use this name resolve to the new id.
      forget_cell_styles
      nil
    end

    # Defines a workbook-level named cell style (<cellStyle> / <cellStyleXfs>) visible in
    # Excel's Cell Styles gallery. The style name can also be referenced in `cell_styles:`
    # on rows or columns.
    #
    # @param name [String, Symbol] Display name of the cell style.
    # @param builtin_id [Integer, nil] Optional Excel built-in style ID (e.g. 16 for Heading 1).
    # @param outline_level [Integer, nil] Optional outline level for built-in heading/outline styles.
    # @param hidden [Boolean, nil] Whether to hide the style from Excel's style gallery UI.
    # @param custom_builtin [Boolean, nil] Whether this overrides a built-in style definition.
    # @param opts [Hash] Style options accepted by {StyleBuilder}.
    # @yield [style_builder]
    # @yieldparam style_builder [Xlsxrb::StyleBuilder]
    # @return [void]
    # @api public
    #: (String | Symbol name, ?builtin_id: Integer?, ?outline_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?, **untyped opts) ?{ (StyleBuilder) -> void } -> void
    def cell_style(name, builtin_id: nil, outline_level: nil, hidden: nil, custom_builtin: nil, **opts)
      check_open!
      DslHelpers.reject_removed_keywords(opts, DslHelpers::CELL_STYLE_CHANGES, "cell_style")
      DslHelpers.check_option_types(:cell_style, { builtin_id: builtin_id, outline_level: outline_level, hidden: hidden, custom_builtin: custom_builtin })
      style_name = DslHelpers.given_name("the name of a style", name)
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      ExcelInput.check_style(style_builder) if @strict_excel_mode
      DslHelpers.check_replaced_style(style_name, @styles[style_name], style_builder)
      DslHelpers.check_cell_style_name(@named_xf_ids.keys, style_name)
      cell_style_format_id, style_id = StyleBuilder.register_named_cell_style(
        style_builder, @style_writer,
        name: style_name,
        builtin_id: builtin_id,
        outline_level: outline_level,
        hidden: hidden,
        custom_builtin: custom_builtin
      )
      @named_xf_ids[style_name] = cell_style_format_id
      @styles[style_name] = style_builder
      @style_name_to_id[style_name] = style_id
      @style_name_to_id.delete("#{style_name}__xlsxrb_date")
      @style_name_to_id.delete("#{style_name}__xlsxrb_time")
      forget_cell_styles
      @has_named_cell_styles = true
      nil
    end

    # Sets or configures the workbook-wide default font.
    # A name other than the one so far takes away its family, charset, and scheme.
    #
    # @param name [String, Hash, Elements::Font, nil] Font name, font options Hash, or a font that was read.
    # @param size [Float, Integer, nil] Font size in points.
    # @param opts [Hash] Additional font options (e.g. `bold:`, `italic:`, `family:`, `charset:`, `color:`).
    # @return [void]
    # @api public
    #: (?String | Symbol | Hash[Symbol, untyped] | Elements::Font | nil name, ?Float | Integer | nil size, **untyped opts) -> void
    def default_font(name = nil, size = nil, **opts)
      check_open!
      name = name.to_h if name.is_a?(Elements::Font)
      font_opts = name.is_a?(Hash) ? name.merge(opts) : opts
      DslHelpers.default_font_options(font_opts, name: (name unless name.is_a?(Hash)), size: size)
      ExcelInput.check_font_name(name.nil? || name.is_a?(Hash) ? font_opts[:name] : name) if @strict_excel_mode
      @style_writer.default_font(name, size, **opts)
      nil
    end

    # Proxy object yielded by the `sheet` method to prevent writing to inactive sheets in streaming mode.
    #
    # The settings that are written at the start of a sheet are given before its first row:
    # `column`, `group_columns`, `freeze_pane`, `split_pane`, `selection`, `sheet_view`,
    # `sheet_format`, `sheet_properties`, `outline_properties`, `tab_color=`, `code_name=`,
    # `fit_to_page=`, and `page_setup` with `fit_to_width` or `fit_to_height`. After a row
    # is written or skipped they raise {Xlsxrb::Error}.
    #
    # A sheet is written to until the next sheet is started or the writer is closed. After that,
    # every method that configures the sheet or writes to it raises {Xlsxrb::Error}.
    #
    # @api public
    class WorksheetProxy
      # @param writer [StreamWriter]
      # @param sheet_name [String]
      def initialize(writer, sheet_name)
        @writer = writer
        @sheet_name = Elements.frozen_value(sheet_name)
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
      # @param range [String, Symbol] The cell range (e.g. "A1:B2").
      # @return [void]
      # @api public
      #: (String | Symbol range) -> void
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
      # @param from_row [Integer, nil] Starting row index (0-based).
      # @param to_column [Integer, nil] Ending column index (0-based).
      # @param to_row [Integer, nil] Ending row index (0-based).
      # @param opts [Hash] The other keywords of the shape, as {Xlsxrb::WorksheetBuilder#shape} takes them.
      # @return [void]
      # @api public
      #: (?preset: Symbol, ?text: (String | Symbol | Numeric)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, **untyped opts) -> void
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
      # @param height [Float, Integer, nil] The row height in points (0 - 409.5).
      # @param hidden [Boolean] Whether the row is hidden.
      # @param custom_height [Boolean, nil] Whether the height is kept when the cells change; false lets the spreadsheet fit it to them. If nil,
      #   a given height is kept.
      # @param outline_level [Integer, nil] Grouping/outline level (0 - 7).
      # @param collapsed [Boolean] Whether the row is collapsed.
      # @return [void]
      # @raise [ArgumentError] If +values+ cannot be read as the cells of a row, as +nil+ cannot.
      # @api public
      #: (Array[untyped] | Hash[untyped, untyped] values, ?cell_styles: untyped, ?row_style: untyped, ?height: Float | Integer | nil, ?hidden: bool, ?custom_height: bool?, ?collapsed: bool, ?outline_level: Integer | nil) -> void
      def row(values, cell_styles: nil, row_style: nil, height: nil, hidden: false, custom_height: nil, collapsed: false, outline_level: nil)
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
      # @param custom_width [Boolean, nil] Whether the width was set, and not left to the spreadsheet. If nil, it was where there is a width.
      # @param outline_level [Integer, nil] Grouping/outline level (0 - 7).
      # @param collapsed [Boolean] Whether the outline group is collapsed.
      # @param column_style [Integer, Symbol, String, Hash, nil] The style of the column: the name of a style, a Hash of a style, or the index of a cell format.
      # @param best_fit [Boolean] Whether the column automatically fits content.
      # @return [void]
      # @api public
      #: (Integer | String | Symbol | Range[Integer | String | Symbol] | Array[Integer | String | Symbol] index, ?width: Float | Integer | nil, ?hidden: bool, ?custom_width: bool?, ?outline_level: Integer | nil, ?collapsed: bool, ?best_fit: bool, ?column_style: (Integer | Symbol | String | Hash[Symbol, untyped])?) -> void
      def column(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_column, ...)
      end

      # Groups multiple columns together with outline hierarchy.
      #
      # @param index [Integer, String, Range, Array] Column index, letter, range, or array.
      # @param outline_level [Integer] Outline level of the group (1 to 7), 1 by default.
      # @param collapsed [Boolean] Whether the group is collapsed: its columns are hidden, and marked as collapsed.
      # @param hidden [Boolean] Whether the columns are hidden.
      # @param width [Float, Integer, nil] Optional column width.
      # @param column_style [Integer, Symbol, String, Hash, nil] Optional style of the columns, as {#column} takes it.
      # @return [void]
      # @api public
      #: (Integer | String | Range[Integer | String] | Array[Integer | String] index, ?outline_level: Integer?, ?collapsed: bool, ?hidden: bool, ?width: Float | Integer | nil, ?column_style: untyped) -> void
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
      #   s.group_rows(outline_level: 1) do
      #     s.row(["Detail 1"])
      #     s.row(["Detail 2"])
      #   end
      #
      # @example A group that is collapsed: its rows are hidden, and the row after it says so
      #   s.group_rows(outline_level: 1, hidden: true) do
      #     s.row(["Detail 1"])
      #     s.row(["Detail 2"])
      #   end
      #   s.row(["Subtotal"], collapsed: true)
      #
      # @param rows [Range, Array, Integer, nil] Unused in streaming write.
      # @param outline_level [Integer] Outline level of the group (1 to 7), 1 by default.
      # @param collapsed [Boolean] Whether the group is collapsed: its rows are hidden, and marked as collapsed.
      # @param hidden [Boolean] Whether the rows are hidden. The rows of a group in the block of a hidden one are hidden too.
      # @yield The block that writes the rows of the group.
      # @return [void]
      # @raise [ArgumentError] If no block is given.
      # @api public
      #: (?untyped rows, ?outline_level: Integer?, ?collapsed: bool, ?hidden: bool) { (self) -> void } -> void
      def group_rows(rows = nil, outline_level: 1, collapsed: false, hidden: false)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        if block_given?
          @writer.__send__(:_sheet_group_rows, rows, outline_level: outline_level, collapsed: collapsed, hidden: hidden) do
            yield self
          end
        else
          @writer.__send__(:_sheet_group_rows, rows, outline_level: outline_level, collapsed: collapsed, hidden: hidden)
        end
      end

      # Configures or queries worksheet-level outline and grouping view properties.
      #
      # @param summary_below [Boolean, nil] Summary rows below detail rows.
      # @param summary_right [Boolean, nil] Summary columns to the right of detail columns.
      # @param show_outline_symbols [Boolean, nil] Outline symbols visible.
      # @param apply_styles [Boolean, nil] Automatic styles applied.
      # @param opts [Hash] Additional options.
      # @return [Elements::OutlineProperties, void]
      # @api public
      #: () -> Elements::OutlineProperties
      #: (?summary_below: bool?, ?summary_right: bool?, ?show_outline_symbols: bool?, ?apply_styles: bool?, **untyped opts) -> void
      def outline_properties(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_outline_properties, ...)
      end

      # Sets worksheet-level outline and grouping view properties.
      #
      # @param opts [Hash, Elements::OutlineProperties, nil] Outline properties; nil clears them.
      # @return [void]
      # @api public
      #: ((Hash[Symbol, untyped] | Elements::OutlineProperties)? opts) -> void
      def outline_properties=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_outline_properties=, opts)
      end

      # Adds a chart to the active sheet.
      #
      # The chart is written without the cached values of its series (+c:numCache+ and
      # +c:strCache+): a stream writes each row as it is given and does not keep it, and a
      # series can refer to the cells of any sheet. A chart of a workbook made by
      # {Xlsxrb.build} is written with them.
      #
      # @example
      #   s.chart(:column) do |chart_builder|
      #     chart_builder.title = "Quarterly Sales"
      #     chart_builder.series(values: "Sheet1!$B$2:$B$5", categories: "Sheet1!$A$2:$A$5", name: "Revenue")
      #   end
      #
      # @param type [Symbol, String, nil] The chart type (:column, :bar, :column3d, :bar3d, :line, :pie, :scatter, :area, :doughnut, :radar).
      #   +:bar+ and +:bar3d+ have horizontal bars, +:column+ and +:column3d+ vertical ones.
      # @param options [Hash] Additional chart options.
      # @yield [chart_builder]
      # @yieldparam chart_builder [Xlsxrb::ChartBuilder] It has the options of the keywords, and changes them.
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
      # @param cell [String, Symbol] The cell reference (e.g. "A1").
      # @param url [String, nil] The target URL or URI.
      # @param display [String, nil] Display text for the link.
      # @param tooltip [String, nil] Tooltip text when hovering.
      # @param location [String, nil] Destination location / URL (keyword alternative).
      # @return [void]
      # @api public
      #: (String | Symbol cell, ?(String | Elements::Hyperlink)? url, ?display: String?, ?tooltip: String?, ?location: String?) -> void
      def hyperlink(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_hyperlink, ...)
      end

      # Returns the auto-filter of the active sheet with its range, criteria, and sort state, or nil if none.
      #
      # @return [Elements::AutoFilter, nil]
      # @api public
      #: () -> Elements::AutoFilter?
      def auto_filter
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_auto_filter)
      end

      # Sets the auto-filter of the active sheet. A range alone leaves the criteria of {#filter_column} and the sort state as
      # they are; a filter with +filter_columns:+ or +sort_state:+ replaces both.
      #
      # @param filter [String, Symbol, Elements::AutoFilter, Hash, nil] The cell range (e.g. "A1:D10"), the filter of
      #   another sheet, or a Hash of +ref:+, +filter_columns:+, and +sort_state:+.
      # @return [void]
      # @raise [ArgumentError] If the range or a keyword is invalid.
      # @api public
      #: ((String | Symbol | Elements::AutoFilter | Hash[Symbol, untyped])? filter) -> void
      def auto_filter=(filter)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_auto_filter=, filter)
      end

      # Sets filter criteria for a column in the auto-filter.
      #
      # @example Simple values filter
      #   s.auto_filter = "A1:D10"
      #   s.filter_column(0, ["Active", "Pending"])
      #
      # @param col_id [Integer, String, Symbol] 0-based index of the column in the range of the auto-filter, or the letter
      #   of a column of the sheet.
      # @param filter [Hash, Array, Elements::FilterColumn] Filter criteria by the names of the attributes of a
      #   {Elements::FilterColumn}, criteria with a +type:+, the values that are shown, or a filter column of another sheet.
      # @return [void]
      # @api public
      #: (Integer | String | Symbol col_id, (Hash[untyped, untyped] | Array[untyped] | Elements::FilterColumn | String | Numeric) filter) -> void
      def filter_column(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_filter_column, ...)
      end

      # Configures or queries sort state on a range.
      #
      # When called with no arguments, returns the {Elements::SortState} value object.
      # When called with arguments, updates sort state and returns nil.
      #
      # @param ref [String, Symbol, nil] The range to sort.
      # @param conditions [Array<Hash>, nil] Sort conditions array.
      # @param opts [Hash] Additional sort options.
      # @return [Elements::SortState, nil, void]
      # @api public
      #: () -> Elements::SortState?
      #: (?(String | Symbol)? ref, ?Array[Hash[untyped, untyped]]? conditions, **untyped opts) -> void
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
      # @param range [String, Symbol, nil] The cell range (e.g. "B2:B10").
      # @param type [Symbol, nil] Validation type (:list, :whole, :decimal, :date, :time, :text_length, :custom).
      # @param opts [Hash] Validation options.
      # @yield [data_validation_builder] Optional configuration block.
      # @return [void]
      # @api public
      #: (?(String | Symbol)? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> void
      def data_validation(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_data_validation, ...)
      end

      # Adds conditional formatting to a range.
      #
      # @example Highlight values greater than 100
      #   s.conditional_format("A1:A10", type: :cell_is, operator: :greater_than, formulas: 100, fill_color: "FFDBEAFE", bold: true)
      #
      # @example The font and fill of matching cells
      #   s.conditional_format("B2:B20", type: :cell_is, operator: :equal, formulas: "0",
      #                        font: { bold: false, color: { auto: true } }, fill: { pattern_type: :none, background_color: "FFFF00" })
      #
      # @param sqref [String, Symbol, nil] The cell range (e.g. "A1:A10").
      # @param type [Symbol, nil] Rule type (:cell_is, :color_scale, :data_bar, :expression).
      # @param opts [Hash] Rule options.
      # @option opts [String, Numeric, Array<String, Numeric>] :formulas The formulas or operands of the rule; one needs no Array.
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
      # @option opts [Hash] :differential_format The format of matching cells as one Hash, where it has a border, a number format, an
      #   alignment, or a protection. A font and a fill alone are given as +font:+ and +fill:+.
      # @option opts [Integer] :differential_format_id Pre-registered differential format index (dxfId).
      # @yield [conditional_format_builder] Optional block for configuration.
      # @return [void]
      # @api public
      #: (?(String | Symbol)? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> void
      def conditional_format(sqref = nil, **opts, &)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_conditional_format, sqref, **opts, &)
      end

      # Adds a formatted Excel Table to the sheet.
      #
      # @example Standard keyword arguments
      #   s.row(["ID", "Name", "Total"])
      #   s.table("A1:C10", columns: ["ID", "Name", "Total"], name: "SalesTable", style_info: "TableStyleMedium9")
      #
      # @example Block syntax
      #   s.row(["ID", "Name", "Total"])
      #   s.table("A1:C10") do |t|
      #     t.columns = ["ID", "Name", "Total"]
      #     t.style_info = "TableStyleMedium9"
      #   end
      #
      # @param ref [String, Symbol, nil] The cell range for the table (e.g. "A1:D10").
      # @param columns [Array<String>, Array<Hash>, nil] Column names or definitions.
      # @param name [String, nil] Table name.
      # @param display_name [String, nil] Display name.
      # @param opts [Hash] Additional options. The +to_h+ of an {Elements::Table} makes that table again.
      # @option opts [Integer] :id The number of the table (default: its place in the workbook). A number that another table has is
      #   replaced by a free one, as in {Elements::Table#to_h} of two workbooks.
      # @option opts [Elements::AutoFilter, Hash, Boolean] :auto_filter false for a table without the buttons of a filter, or the filter
      #   (default: one over the whole table if it has a header row).
      # @option opts [String, Hash, Elements::TableStyleInfo, false] :style_info The style of the table: the name of a table style
      #   (e.g. "TableStyleMedium2"), a Hash of the name and the flags of the style, or false for a table without a style
      #   (e.g. +{ name: "TableStyleMedium2", show_row_stripes: false, show_first_column: true }+).
      # @yield [table_builder] Optional configuration block.
      # @return [void]
      # @api public
      #: (?(String | Symbol)? ref, ?columns: untyped, ?name: (String | Symbol)?, ?display_name: (String | Symbol)?, **untyped opts) ?{ (TableBuilder) -> void } -> void
      def table(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_table, ...)
      end

      # Adds a comment to a cell.
      #
      # @example
      #   s.comment("A1", "Reviewed and approved", author: "Auditor")
      #
      # @param cell [String, Symbol] The cell reference (e.g. "A1").
      # @param text [String, Elements::RichText] The comment text, or rich text made with {Xlsxrb.rich_text}.
      # @param author [String] The author name.
      # @param visible [Boolean] Whether the comment is always shown instead of on hover.
      # @param from_column [Integer, nil] Starting column index of the comment box (0-based).
      # @param from_column_offset [Integer, Float, nil] Starting column offset in points.
      # @param from_row [Integer, nil] Starting row index of the comment box (0-based).
      # @param from_row_offset [Integer, Float, nil] Starting row offset in points.
      # @param to_column [Integer, nil] Ending column index of the comment box (0-based).
      # @param to_column_offset [Integer, Float, nil] Ending column offset in points.
      # @param to_row [Integer, nil] Ending row index of the comment box (0-based).
      # @param to_row_offset [Integer, Float, nil] Ending row offset in points.
      # @return [void]
      # @api public
      #: (String | Symbol cell, String | Symbol | Numeric | Elements::RichText | Elements::Comment text, ?author: String | Symbol, ?visible: bool, ?from_column: Integer?, ?from_column_offset: Numeric?, ?from_row: Integer?, ?from_row_offset: Numeric?, ?to_column: Integer?, ?to_column_offset: Numeric?, ?to_row: Integer?, ?to_row_offset: Numeric?) -> void
      def comment(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_comment, ...)
      end

      # Adds a threaded comment to a cell.
      #
      # @param cell [String, Symbol] The cell reference (e.g. "A1").
      # @param text [String] The comment text.
      # @param author [String] The author name.
      # @param created [Time, Date, String, nil] When the comment was created. A String is in ISO 8601, and in UTC
      #   where it has no time zone. Without it, the time of the call.
      # @param id [String, nil] GUID of this comment, such as SecureRandom.uuid returns. Without it, a new one.
      # @param parent_id [String, nil] GUID of the comment before this one that starts the thread, for a reply.
      # @param resolved [Boolean, nil] Optional resolved flag.
      # @param author_id [String, nil] Optional author/user ID.
      # @param provider_id [String, nil] Optional provider ID.
      # @return [void]
      # @api public
      #: (String | Symbol cell, String | Symbol | Numeric | Elements::ThreadedComment text, ?author: untyped, ?created: untyped, ?id: (String | Symbol)?, ?parent_id: (String | Symbol)?, ?resolved: bool?, ?author_id: (String | Symbol)?, ?provider_id: String?) -> void
      def threaded_comment(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_threaded_comment, ...)
      end

      # Adds a Pivot Table to the sheet.
      #
      # The +to_h+ of a pivot table that was read gives all of its keywords; see {WorksheetBuilder#pivot_table}.
      #
      # @param source_ref [String, Symbol, nil] Source data range reference (e.g. "Sheet1!A1:D100"). It can be left out if +cache:+ or +source_name:+ gives the source.
      # @param row_fields [Array<String>] Field names for rows.
      # @param data_fields [Array<String>] Field names for data values.
      # @param column_fields [Array<String>, nil] Field names for columns.
      # @param page_fields [Array<String, Integer, Hash>, nil] Fields that filter the pivot table: field names or indices, or a Hash with +field:+ and
      #   +item:+, the index in the +items:+ of the field of the one that is shown. Excel places them above the pivot table, with an empty row between.
      # @param destination [String, Symbol, nil] Cell of the top-left corner of the pivot table (default: "E1", or as many rows below it as the page fields need).
      #   The cells the table takes have to be empty: Excel shows #SPILL! in it otherwise.
      # @param name [String, nil] Pivot table name.
      # @param field_names [Array<String>, nil] Override field names.
      # @param items [Hash{Integer => Array}, nil] Items of each field, by 0-based field index.
      # @param opts [Hash] Additional options.
      # @option opts [String, Hash, Elements::PivotTableStyleInfo] :style_info The style: its name (e.g. "PivotStyleLight16"), or a Hash of +name:+ and
      #   the flags +show_row_headers:+, +show_column_headers:+, +show_row_stripes:+, +show_column_stripes:+, and +show_last_column:+.
      # @option opts [Hash] :cache The settings of the cache, in which the file keeps the source: +save_data:+, +enable_refresh:+, +refreshed_by:+,
      #   +refreshed_version:+, +created_version:+, +record_count:+, and +optimize_memory:+. It takes the source, the fields, and the records, too,
      #   as {Elements::PivotCache} holds them.
      # @option opts [Array<Hash, Elements::PivotField>] :fields How each field is shown, one for each column of the source, as {Elements::PivotField} holds it.
      # @return [void]
      # @api public
      #: (?(String | Symbol)? source_ref, row_fields: untyped, data_fields: untyped, ?column_fields: untyped, ?page_fields: untyped, ?destination: (String | Symbol)?, ?name: String?, ?field_names: untyped, ?items: untyped, **untyped opts) -> void
      def pivot_table(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_pivot_table, ...)
      end

      # Adds sparklines to the sheet.
      #
      # @example
      #   s.sparkline_group(sparklines: [{ formula: "Sheet1!A1:E1", sqref: "F1" }], type: :line)
      #
      # @param sparklines [Array<Hash, String>] Array of { formula:, sqref: } hashes. A
      #   data range without a sheet, such as "A1:E1", is that of this sheet. A String
      #   is the cell of a sparkline that is written without a data range, as in Xlsxrb.build.
      # @param type [Symbol, nil] :line (default), :column, or :stacked.
      # @param opts [Hash] Additional sparkline options.
      # @return [void]
      # @api public
      #: (sparklines: Array[String | Hash[Symbol, untyped] | Elements::Sparkline], ?type: Symbol?, **untyped opts) -> void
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
      #: (Hash[Symbol, untyped] | Elements::SheetProperties | nil opts) -> void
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
      # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference. Without +columns:+ the whole rows.
      # @param range [String, Symbol, nil] Cell range reference.
      # @param sheet [String, nil] Reference sheet name (defaults to current sheet).
      # @param scope [String, Symbol, Integer, nil] Name or 0-based index of the sheet that the name belongs to, :sheet for this one, or :workbook (the default).
      # @param comment [String, nil] Comment that Excel shows for the name in its Name Manager.
      # @return [void]
      # @api public
      #: (String name, ?untyped value, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?sheet: String?, ?scope: (String | Symbol | Integer)?, ?comment: String?) -> void
      def defined_name(name, value = nil, hidden: false, columns: nil, rows: nil, range: nil, sheet: nil, scope: nil, comment: nil)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        local_sheet = DslHelpers.resolve_defined_name_scope(scope, current_sheet: @sheet_name)
        @writer.__send__(:add_defined_name, name, value, local_sheet, hidden, comment, sheet: sheet, columns: columns, rows: rows, range: range, default_sheet: @sheet_name)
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
      #: (?row: Integer | nil, ?column: (Integer | String)?, ?top_left_cell: (String | Symbol)?, ?active_pane: Symbol?) -> void
      def freeze_pane(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_freeze_pane, ...)
      end

      # Sets or clears freeze pane configuration.
      #
      # @param opts [Elements::FreezePane, Hash, nil] Freeze pane options.
      # @return [void]
      # @api public
      #: (Elements::FreezePane | Hash[Symbol | String, untyped] | nil opts) -> void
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
      # @param range [String, Symbol, nil] Cell range (e.g. "A1:G50").
      # @return [String, nil]
      # @api public
      #: ((String | Symbol)? range) -> String?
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

        @writer.__send__(:_sheet_print_titles=, DslHelpers.given_options("print_titles=", opts))
        opts
      end
      # simplecov:enable

      # Splits sheet view into panes or queries split pane settings (<pane>).
      #
      # When called with no arguments, returns the {Elements::SplitPane} value object or nil.
      # When called with arguments, configures the split pane and returns nil.
      #
      # @param x_split [Integer, Float, nil] Distance of the split from the left edge in points.
      # @param y_split [Integer, Float, nil] Distance of the split from the top edge in points.
      # @param top_left_cell [String, Symbol, nil] Top-left visible cell in bottom-right pane.
      # @param active_pane [String, Symbol, nil] Active pane identifier.
      # @param state [String, Symbol, nil] Split state.
      # @return [Elements::SplitPane, nil, void]
      # @api public
      #: () -> Elements::SplitPane?
      #: (?x_split: Numeric?, ?y_split: Numeric?, ?top_left_cell: (String | Symbol)?, ?active_pane: Symbol?) -> void
      def split_pane(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_split_pane, ...)
      end

      # Sets or clears split pane configuration.
      #
      # @param opts [Elements::SplitPane, Hash, nil] Split pane options.
      # @return [void]
      # @api public
      #: (Elements::SplitPane | Hash[Symbol | String, untyped] | nil opts) -> void
      def split_pane=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_split_pane=, opts)
      end

      # Adds the active cell and the selected ranges of a pane (<selection>).
      #
      # A frozen or split sheet has a selection for each of its panes. A call for another +pane+ adds
      # its selection, and one for the same pane replaces it.
      #
      # {#selections} returns what the sheet has.
      #
      # @param active_cell [String, Symbol, nil] Cell reference (e.g. "A1") or range (e.g. "A1:D10").
      # @param sqref [String, Symbol, nil] Selection range.
      # @param pane [Symbol, nil] Pane identifier.
      # @return [void]
      # @raise [ArgumentError] If neither a cell, a range, nor a pane is given.
      # @api public
      #: (?(String | Symbol)? active_cell, ?sqref: (String | Symbol)?, ?pane: Symbol?) -> void
      def selection(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_selection, ...)
      end

      # Returns the selection of each pane defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::Selection>] A frozen copy; {#selection} adds to the sheet.
      # @api public
      #: () -> Array[Elements::Selection]
      def selections
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :selections)
      end

      # Sets or clears the selection configuration.
      #
      # @param opts [Elements::Selection, Array<Elements::Selection, Hash>, Hash, nil]
      # @return [void]
      # @api public
      #: (Elements::Selection | Array[Elements::Selection | Hash[Symbol | String, untyped]] | Hash[Symbol | String, untyped] | nil opts) -> void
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
      #: (Hash[Symbol, untyped] | Elements::PageSetup | nil opts) -> void
      def page_setup=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_page_setup=, opts)
      end

      # Configures or queries header and footer text for printing (<headerFooter>).
      #
      # When called with no arguments, returns the {Elements::HeaderFooter} value object.
      # When called with keyword arguments, updates headers and footers and returns nil.
      #
      # Excel shows +first_header:+ and +first_footer:+ with +different_first: true+, and +even_header:+ and
      # +even_footer:+ with +different_odd_even: true+.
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
      #: (Hash[Symbol, untyped] | Elements::HeaderFooter | nil opts) -> void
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
      #: (Hash[Symbol, untyped] | Elements::PrintOptions | nil opts) -> void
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
      # @param extension [String, Symbol, nil] Optional expected image extension; auto-detected from bytes when nil.
      # @param from_column [Integer, nil] Starting column index (0-based).
      # @param from_row [Integer, nil] Starting row index (0-based).
      # @param to_column [Integer, nil] Ending column index (0-based).
      # @param to_row [Integer, nil] Ending row index (0-based).
      # @param opts [Hash] Additional anchor and sizing options.
      # @option opts [Integer] :width_emu Width in EMUs (English Metric Units), together with +height_emu:+. An image
      #   with a size and without +to_column:+ and +to_row:+ is drawn in that size; Excel ignores the size of any other.
      # @option opts [Integer] :height_emu Height in EMUs.
      # @option opts [Hash, Elements::DrawingLine] :line Border line: `{ color:, width: }`, the width in points.
      # @option opts [Hash, Elements::SourceRect] :source_rect Part of the image that is shown: how much of each
      #   side is cropped, in percent (`{ top:, bottom:, left:, right: }`, -100 to 100).
      # @option opts [Integer, Float] :alpha_modulation Opacity in percent, 0 to 100.
      # @option opts [Integer, Float] :rotation Rotation in degrees, -360 to 360, clockwise if positive.
      # @option opts [Integer, Float] :from_column_offset Distance in points from the left edge of the first column,
      #   0 to 1584. +:to_column_offset+ is that in the last column.
      # @option opts [Integer, Float] :from_row_offset Distance in points from the top edge of the first row, 0 to
      #   409.5. +:to_row_offset+ is that in the last row.
      # @option opts [String] :filename Name of the file that an image which was read came from. Its extension is the
      #   one of the format of the image; the file gets its name when the workbook is written.
      # @return [void]
      # @api public
      #: (String | Pathname | IO | StringIO file_data, ?extension: (String | Symbol)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, **untyped opts) -> void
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
      #: (String | Pathname | IO | StringIO data, ?position: Symbol, ?extension: (String | Symbol)?, ?width: Numeric?, ?height: Numeric?) -> void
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
      #: (Hash[Symbol, untyped] | Elements::SheetView | nil opts) -> void
      def sheet_view=(opts)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_view=, opts)
      end

      # Configures or gets sheet format properties (e.g. default_row_height, default_column_width).
      #
      # A +default_row_height:+ sets +custom_height: true+ unless +custom_height:+ is given, because Excel takes no other
      # height without it. To take over the format of a loaded sheet as it is, pass the object to {#sheet_format=}.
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
      #: (Hash[Symbol, untyped] | Elements::SheetFormat | nil opts) -> void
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
      # @param sqref [String, Symbol] Cell range (e.g. "A1:B10").
      # @param password [String, nil] Optional password or hash.
      # @param opts [Hash] Additional options.
      # @return [void]
      # @api public
      #: (String name, String | Symbol sqref, ?password: String?, **untyped opts) -> void
      def protected_range(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_protected_range, ...)
      end

      # Adds a cell watch to the sheet.
      #
      # @param ref [String, Symbol] Cell reference (e.g. "A1").
      # @return [void]
      # @api public
      #: (String | Symbol ref) -> void
      def cell_watch(...)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_cell_watch, ...)
      end

      # Adds an ignored error entry to the sheet.
      #
      # @param sqref [String, Symbol] Cell range reference (e.g. "A1" or "A1:B10").
      # @param opts [Hash] Error check flags to ignore.
      # @return [void]
      # @api public
      #: (String | Symbol sqref, ?evaluation_error: bool, ?two_digit_text_year: bool, ?number_stored_as_text: bool, ?formula: bool, ?formula_range: bool, ?unlocked_formula: bool, ?empty_cell_reference: bool, ?list_data_validation: bool, ?calculated_column: bool) -> void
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

      # Returns the merged cell ranges defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<String>] A frozen copy; {#merge} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[String]
      def merged_cells
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :merged_cells)
      end

      # Returns the hyperlinks defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::Hyperlink>] A frozen copy; {#hyperlink} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::Hyperlink]
      def hyperlinks
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :hyperlinks)
      end

      # Returns the hyperlinks defined for this worksheet so far by the uppercase reference of their cell,
      # as a built worksheet holds them.
      #
      # @return [Hash{String => Elements::Hyperlink}] A frozen copy; {#hyperlink} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Hash[String, Elements::Hyperlink]
      def hyperlinks_by_ref
        DslHelpers.hyperlinks_by_ref(hyperlinks)
      end

      # Returns the tables defined for this worksheet so far, as a built worksheet holds them.
      # The workbook gives a table its id, its display name, and the range of its filter when it is built,
      # so they are not set here.
      #
      # @return [Array<Elements::Table>] A frozen copy; {#table} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::Table]
      def tables
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :tables)
      end

      # Returns the data validation rules defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::DataValidation>] A frozen copy; {#data_validation} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::DataValidation]
      def data_validations
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :data_validations)
      end

      # Returns the conditional format rules defined for this worksheet so far, as a built worksheet holds them.
      # The workbook gives a rule its priority and the index of its format when it is built, so they are not
      # set here, and the font and fill options given with a rule are held as they were given.
      #
      # @return [Array<Elements::ConditionalFormat>] A frozen copy; {#conditional_format} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::ConditionalFormat]
      def conditional_formats
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :conditional_formats)
      end

      # Returns the comments defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::Comment>] A frozen copy; {#comment} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::Comment]
      def comments
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :comments)
      end

      # Returns the threaded comments defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::ThreadedComment>] A frozen copy; {#threaded_comment} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::ThreadedComment]
      def threaded_comments
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :threaded_comments)
      end

      # Returns the sparkline groups defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::SparklineGroup>] A frozen copy; {#sparkline_group} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::SparklineGroup]
      def sparkline_groups
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :sparkline_groups)
      end

      # Returns the pivot tables defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::PivotTable>] A frozen copy; {#pivot_table} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::PivotTable]
      def pivot_tables
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :pivot_tables)
      end

      # Returns the row page breaks defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::PageBreak>] A frozen copy; {#row_break} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::PageBreak]
      def row_breaks
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :row_breaks)
      end

      # Returns the column page breaks defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::PageBreak>] A frozen copy; {#column_break} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::PageBreak]
      def column_breaks
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :column_breaks)
      end

      # Returns the protected ranges defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<Elements::ProtectedRange>] A frozen copy; {#protected_range} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[Elements::ProtectedRange]
      def protected_ranges
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :protected_ranges)
      end

      # Returns the watched cells defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Array<String>] A frozen copy; {#cell_watch} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Array[String]
      def cell_watches
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :cell_watches)
      end

      # Returns the filter criteria of the auto filter, by 0-based column index defined for this worksheet so far, as a built worksheet holds them.
      #
      # @return [Hash{Integer => Elements::FilterColumn}] A frozen copy; {#filter_column} adds to the sheet.
      # @raise [Xlsxrb::Error] If the sheet is no longer the one being written: a stream keeps them only until then.
      # @api public
      #: () -> Hash[Integer, Elements::FilterColumn]
      def filter_columns
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_held_as, :filter_columns)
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
      # @param spec [Elements::PhoneticProperties, Hash, Integer, nil] Options hash or font ID integer.
      # @return [Elements::PhoneticProperties, Hash[Symbol, untyped], Integer, nil]
      # @api public
      #: (Elements::PhoneticProperties | Hash[Symbol | String, untyped] | Integer | nil spec) -> (Elements::PhoneticProperties | Hash[Symbol | String, untyped] | Integer | nil)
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
      # When called with no arguments, returns the {Elements::SheetCalculationProperties} value object or nil.
      # When called with keyword options, updates calculation properties and returns nil.
      #
      # @param opts [Hash] Calculation properties options (e.g. `full_calculation_on_load: true`).
      # @return [Elements::SheetCalculationProperties, nil, void]
      # @api public
      #: () -> Elements::SheetCalculationProperties?
      #: (**untyped opts) -> void
      def sheet_calculation_properties(**opts)
        if opts.empty?
          @writer.__send__(:_sheet_sheet_calc_properties)
        else
          raise inactive_sheet_error if @writer.current_sheet != @sheet_name

          @writer.__send__(:_sheet_sheet_calc_properties, **opts)
        end
      end

      # Sets worksheet calculation properties (<sheetCalcPr>).
      #
      # @param spec [Hash, Elements::SheetCalculationProperties, nil] Calculation properties hash or value object.
      # @return [Hash, Elements::SheetCalculationProperties, nil]
      # @api public
      #: ((Hash[Symbol, untyped] | Elements::SheetCalculationProperties)? spec) -> (Hash[Symbol, untyped] | Elements::SheetCalculationProperties | nil)
      def sheet_calculation_properties=(spec)
        raise inactive_sheet_error if @writer.current_sheet != @sheet_name

        @writer.__send__(:_sheet_sheet_calc_properties=, spec)
      end

      private

      # The error for writing through a proxy whose sheet is not the current sheet: an
      # earlier sheet, or a sheet that was never created.
      #: () -> Error
      def inactive_sheet_error
        return Error.new("The workbook is closed: configure sheet '#{@sheet_name}' and write its rows inside the block given to Xlsxrb.write") if @writer.__send__(:closed?)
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
      Elements.frozen_value(names)
    end

    # Adds a new sheet to the workbook, makes it the current sheet, and starts streaming
    # rows into it. Rows can be written to it until the next sheet is added.
    #
    # @param name [String, Symbol, nil] Sheet name (max 31 characters).
    # @param state [Symbol, String, nil] Sheet visibility state (:visible, :hidden, :very_hidden).
    # @param tab_color [String, Hash, Symbol, nil] Tab color hex string (e.g. "FF0000") or hash options.
    # @param code_name [String, Symbol, nil] Internal VBA code name of the sheet.
    # @param opts [Hash] Sheet-level configuration.
    # @yield [sheet_proxy]
    # @yieldparam sheet_proxy [WorksheetProxy] The streaming sheet proxy.
    # @return [WorksheetProxy] The writer of the new sheet, the same object that {#[]}
    #   returns for it.
    # @api public
    #: (?(String | Symbol)? name, ?state: Symbol?, ?tab_color: String | Hash[Symbol, untyped] | Symbol | nil, ?code_name: String | Symbol | nil, **untyped opts) ?{ (WorksheetProxy) -> void } -> WorksheetProxy
    def sheet(name = nil, state: nil, tab_color: nil, code_name: nil, **opts)
      check_open!
      sheet_count = @sheets.size + (@current_sheet ? 1 : 0)
      name = DslHelpers.sheet_name(name) || DslHelpers.free_sheet_name(sheet_count + 1, @sheet_name_keys)
      ExcelInput.check_sheet_name(name) if @strict_excel_mode
      raise ArgumentError, "Sheet name '#{name}' must be <= 31 characters, counted in UTF-16 code units as Excel does (Excel limitation)" if @strict_excel_mode && Ooxml::Utils.utf16_length(name) > 31
      raise ArgumentError, "Sheet name '#{name}' contains invalid characters (Excel limitation)" if name.match?(Elements::Worksheet.forbidden_name_chars)
      raise ArgumentError, "Sheet name '#{name}' cannot start or end with an apostrophe (Excel limitation)" if @strict_excel_mode && (name.start_with?("'") || name.end_with?("'"))
      raise ArgumentError, "Sheet name '#{name}' is reserved by Excel (Excel limitation)" if @strict_excel_mode && name.casecmp?("History")

      name_key = DslHelpers.excel_name_key(name)
      raise ArgumentError, "Sheet name '#{name}' is already used. Excel requires unique sheet names." if @strict_excel_mode && @sheet_name_keys.key?(name_key)

      active = opts.delete(:active)
      state = opts.delete(:state) if opts.key?(:state)
      hidden = opts.delete(:hidden)
      code_name = opts.delete(:code_name) if opts.key?(:code_name)
      tab_color = opts.delete(:tab_color) if opts.key?(:tab_color)
      DslHelpers.check_option_types(:sheet, { active: active, hidden: hidden })
      state ||= :hidden if hidden
      state = Elements::Enums.normalize_input!(:sheet_state, state, name: :state) || :visible
      ExcelInput.check_length("The code_name of a sheet", :code_name, code_name) if @strict_excel_mode
      DslHelpers.check_option_types(:sheet, { code_name: code_name })
      properties = opts.empty? ? {} : DslHelpers.normalize_sheet_properties_options(opts)
      tab_color &&= DslHelpers.normalize_tab_color(tab_color)

      internal_sheet_setup(name, state: state)
      @sheet_name_keys[name_key] = true
      if active
        @active_sheet = Elements.frozen_value(name)
        @workbook_view.delete(:active_sheet_index)
        @current_sheet_view[:tab_selected] = true
      end
      @current_settings.called(:sheet_properties) unless opts.empty?
      @current_sheet_properties.update({ tab_color: tab_color, code_name: code_name&.to_s }.compact, properties)

      proxy = @sheet_proxies[name] = WorksheetProxy.new(self, name)
      yield proxy if block_given?
      proxy
    end

    # Returns the {WorksheetProxy} of a sheet of this workbook. Without an argument, it
    # returns the writer of the current sheet, and adds a sheet when the workbook has none.
    # Only the current sheet can be written; the writer of an earlier sheet raises
    # {Xlsxrb::Error} when rows or settings are given to it.
    #
    # @param name_or_index [String, Symbol, Integer, nil] Sheet name, compared as Excel compares names, or 0-based sheet index.
    # @yield [proxy]
    # @yieldparam proxy [WorksheetProxy]
    # @return [WorksheetProxy, nil] nil if the workbook has no sheet with that name or at that index.
    # @raise [ArgumentError] If a block is given for a sheet that the workbook does not have.
    # @api public
    #: (?String | Symbol | Integer | nil name_or_index) ?{ (WorksheetProxy) -> void } -> WorksheetProxy?
    def [](name_or_index = nil)
      place = name_or_index.is_a?(Integer) ? name_or_index : DslHelpers.sheet_place(sheet_names, name_or_index) unless name_or_index.nil?
      target_name = if name_or_index.nil?
                      @current_sheet || sheet.name
                    elsif place
                      sheet_names[place]
                    end
      unless target_name
        raise ArgumentError, "Sheet #{name_or_index.inspect} does not exist. Create it with sheet." if block_given?

        return
      end

      proxy = @sheet_proxies[target_name] || WorksheetProxy.new(self, target_name)
      yield proxy if block_given?
      proxy
    end

    # Internal: Start or switch to a named sheet (internal helper).
    # @api private
    # @rbs %a{rbs:test:skip}
    #: (?String? name, ?state: Symbol) ?{ (WorksheetProxy) -> void } -> (WorksheetProxy | nil)
    def internal_sheet_setup(name = nil, state: :visible)
      Deprecation.warn_internal("StreamWriter#internal_sheet_setup")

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
      @current_row_writer.date_style_resolver = method(:date_style_id)
      @current_row_writer.strict_excel_mode = @strict_excel_mode
      @current_row_writer.instance_variable_set(:@started, true)

      @current_settings = DslHelpers::Settings.new
      @current_columns = []
      @current_column_style_names = {} # column index => style name, for date style variants
      @current_charts = []
      @current_hyperlinks = []
      @current_auto_filter = nil
      @current_filter_columns = {} #: Hash[Integer | String, untyped]
      @current_sort_state = nil
      @current_data_validations = []
      @current_conditional_formats = []
      @current_tables = []
      @current_checked_rows = {}
      @current_held_rows = {}
      @current_last_index = nil
      @current_last_values = nil
      @current_pivot_tables = []
      @current_sparkline_groups = []
      @current_comments = []
      @current_commented_cells = {}
      @current_threads = {}
      @current_linked_cells = {}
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
      @current_protected_names = Set.new #: Set[String]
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
    # @rbs %a{rbs:test:skip}
    #: () -> void
    def start_sheet_entry
      Deprecation.warn_internal("StreamWriter#start_sheet_entry")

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
      @dynamic_formulas ||= @current_row_writer.dynamic_formulas?
      rows_before = @current_row_writer
      @current_row_writer = Ooxml::WorksheetWriter.new(zip_io, date1904: date1904)
      @current_row_writer.take_shared_formulas(rows_before)
      @current_row_writer.date_style_resolver = method(:date_style_id)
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

    # Gets the internal code name of the current worksheet (or workbook if no sheet is open).
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      Elements.frozen_value(@current_sheet.nil? ? @workbook_properties[:code_name] : @current_sheet_properties[:code_name])
    end

    # Sets the internal code name of the current worksheet (or workbook if no sheet is open).
    #
    # @param val [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil val) -> String?
    def code_name=(val)
      check_open!
      ExcelInput.check_length("The code_name of a #{@current_sheet.nil? ? "workbook" : "sheet"}", :code_name, val) if @strict_excel_mode
      DslHelpers.check_option_types(:sheet, { code_name: val })
      if @current_sheet.nil?
        @workbook_properties[:code_name] = val&.to_s
      else
        check_sheet_setting_before_rows!("code_name=")
        @current_sheet_properties[:code_name] = val&.to_s
      end
    end

    # --- Workbook-Level Methods ---

    # Adds a defined name.
    #
    # @param name [String] The defined name.
    # @param value [Object, nil] The formula or value expression.
    # @param sheet [String, nil] Reference sheet name.
    # @param scope [String, Symbol, Integer, nil] Name or 0-based index of the sheet that the name belongs to, or :workbook (the default).
    # @param hidden [Boolean] Whether the defined name is hidden.
    # @param columns [Integer, String, nil] Column index or letter for coordinate-based reference.
    # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference. Without +columns:+ the whole rows.
    # @param range [String, Symbol, nil] Cell range reference.
    # @param comment [String, nil] Comment that Excel shows for the name in its Name Manager.
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?sheet: String?, ?scope: (String | Symbol | Integer)?, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?comment: String?) -> void
    def defined_name(name, value = nil, sheet: nil, scope: nil, hidden: false, columns: nil, rows: nil, range: nil, comment: nil)
      check_open!
      add_defined_name(name, value, DslHelpers.resolve_defined_name_scope(scope), hidden, comment, sheet: sheet, columns: columns, rows: rows, range: range)
    end

    # Returns workbook-level defined names.
    #
    # @return [Array<Elements::DefinedName>]
    # @api public
    #: () -> Array[Elements::DefinedName]
    def defined_names
      @defined_names.map { |dn| dn.is_a?(Elements::DefinedName) ? dn : Elements::DefinedName.new(**dn) }.freeze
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
        check_open!
        protection = DslHelpers.normalize_workbook_protection(opts)
        @settings.called(:workbook_protection)
        @workbook_protection = protection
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
      check_open!
      @workbook_protection = opts.is_a?(Elements::MetadataRecord) ? opts.to_h : (opts && DslHelpers.normalize_workbook_protection(DslHelpers.given_options("workbook_protection=", opts)))
      @settings.assigned(:workbook_protection, opts)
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

      check_open!
      validated = DslHelpers.check_option_types(:core_properties, DslHelpers.validate_strict_keywords(Elements::CoreProperties, opts))
      validated[:created] = Elements::CoreProperties.parse_timestamp(validated[:created], name: :created) if validated.key?(:created)
      validated[:modified] = Elements::CoreProperties.parse_timestamp(validated[:modified], name: :modified) if validated.key?(:modified)
      @settings.called(:core_properties)
      @core_properties.merge!(validated)
      nil
    end

    # Replaces core document properties.
    #
    # @param props [Hash, Elements::CoreProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::CoreProperties | nil props) -> void
    def core_properties=(props)
      check_open!
      h = DslHelpers.given_options("core_properties=", props)
      validated = DslHelpers.check_option_types(:core_properties, DslHelpers.validate_strict_keywords(Elements::CoreProperties, h))
      validated[:created] = Elements::CoreProperties.parse_timestamp(validated[:created], name: :created) if validated.key?(:created)
      validated[:modified] = Elements::CoreProperties.parse_timestamp(validated[:modified], name: :modified) if validated.key?(:modified)
      @core_properties = validated
      @settings.assigned(:core_properties, props)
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

      check_open!
      validated = DslHelpers.normalize_app_properties(opts)
      ExcelInput.check_app_version(validated[:app_version]) if @strict_excel_mode
      @settings.called(:app_properties)
      @app_properties.merge!(validated)
      nil
    end

    # Replaces application document properties.
    #
    # @param props [Hash, Elements::AppProperties]
    # @return [void]
    # @api public
    #: (Hash[Symbol, untyped] | Elements::AppProperties | nil props) -> void
    def app_properties=(props)
      check_open!
      props = DslHelpers.given_options("app_properties=", props) unless props.is_a?(Elements::AppProperties)
      validated = DslHelpers.normalize_app_properties(props)
      ExcelInput.check_app_version(validated[:app_version]) if @strict_excel_mode
      @app_properties = validated
      @settings.assigned(:app_properties, props)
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
    #: (String | ::Symbol name, String | ::Symbol | Numeric | bool | Time | Date value, ?type: ::Symbol?, ?link_target: (String | ::Symbol)?) -> void
    def custom_property(name, value, type: nil, link_target: nil)
      check_open!
      raise ArgumentError, "custom property value must not be nil" if value.nil?

      link_target = DslHelpers.check_option_types(:custom_property, { link_target: link_target }).fetch(:link_target)

      name = DslHelpers.given_name("the name of a custom property", name)
      if @strict_excel_mode
        DslHelpers.check_custom_property_name!(name, @custom_property_names)
        ExcelInput.check_custom_property(name)
      end
      DslHelpers.check_custom_property_value(value, type)

      prop = Elements::CustomProperty.new(name: name, value: value, type: type, link_target: link_target)
      DslHelpers.add_custom_property(@custom_properties, prop)
      @custom_property_names[name.downcase] = name
      nil
    end

    # Returns custom document properties.
    #
    # @return [Hash<String, Elements::CustomProperty>]
    # @api public
    #: () -> Hash[String, Elements::CustomProperty]
    def custom_properties
      @custom_properties.dup.freeze
    end

    # Finalizes and writes all streaming sheet contents to the destination target.
    # Closing a writer that is already closed does nothing.
    #
    # @return [void]
    # @api private
    #: () -> untyped
    def close
      return if @closed

      raise ArgumentError, "Workbook must contain at least one sheet (Excel limitation)" if @strict_excel_mode && @sheets.empty? && @current_sheet.nil?

      flush_current_sheet
      name_pivot_fields

      raise ArgumentError, "Workbook must contain at least one visible sheet (Excel limitation)" if @strict_excel_mode && @sheets.none? { |s| (s.is_a?(Hash) ? s[:state] : s.state) == :visible }

      if @strict_excel_mode
        ExcelInput.check_format_indexes(@format_indexes, @differential_formats&.size || 0)
        ExcelInput.check_style_index(@last_style_index, @style_writer.xf_entries.size)
      end
      styles_definition = {
        fonts: @style_writer.style_fonts,
        fills: @style_writer.fills.dup,
        borders: @style_writer.borders.dup,
        cell_formats: @style_writer.xf_entries.dup,
        number_formats: @style_writer.number_formats.dup,
        differential_formats: @differential_formats || []
      }
      if @has_named_cell_styles
        styles_definition[:cell_style_formats] = @style_writer.cell_style_formats.dup
        styles_definition[:cell_styles] = @style_writer.cell_style_names.dup
      end

      resolved_names = resolve_defined_names(@defined_names, @sheets)
      if @strict_excel_mode && !resolved_names.empty?
        DslHelpers.check_defined_name_scopes!(resolved_names)
        all_tables = @sheets.flat_map { |s| s[:tables] || [] }
        DslHelpers.check_table_defined_name_collisions!(all_tables, resolved_names)
      end

      wb_view = @workbook_view.dup
      wb_view[:active_sheet_index] = @active_sheet unless @active_sheet.nil?
      wb_view[:first_sheet_index] = @first_sheet unless @first_sheet.nil?

      core_properties = DslHelpers.written_core_properties(@core_properties)
      app_properties = DslHelpers.written_app_properties(@app_properties)
      wb_writer = Ooxml::WorkbookWriter.new(
        sheets: @sheets,
        shared_strings: @shared_strings_writer,
        styles: styles_definition,
        defined_names: resolved_names.empty? ? nil : resolved_names,
        core_properties: core_properties.empty? ? nil : core_properties,
        app_properties: app_properties.empty? ? nil : app_properties,
        custom_properties: @custom_properties.empty? ? nil : @custom_properties.values,
        workbook_protection: @workbook_protection,
        workbook_properties: @workbook_properties,
        workbook_view: wb_view,
        calculation_properties: @calculation_properties,
        dynamic_formulas: @dynamic_formulas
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
      @shared_strings_writer&.close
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
      raise Error, "The workbook is closed: configure it and define its sheets and styles inside the block given to Xlsxrb.write" if @closed
    end

    #: () -> bool
    def closed?
      @closed
    end

    # The size in bytes of what has been written to the target; the size of the file once the writer is closed.
    #: () -> Integer
    def bytes_written
      @zip.bytes_written
    end

    # rubocop:disable Style/OptionalBooleanParameter
    #: (Array[untyped] | Hash[untyped, untyped] values, ?untyped cell_styles, ?untyped row_style, ?(Float | Integer | nil) height, ?bool hidden, ?bool? custom_height, ?bool collapsed, ?(Integer | nil) outline_level) -> void
    def _sheet_row(values, cell_styles = nil, row_style = nil, height = nil, hidden = false, custom_height = nil, collapsed = false, outline_level = nil)
      DslHelpers.check_row_values!(values, DslHelpers::STREAMED_ROW_READERS) unless values.is_a?(Array) || values.is_a?(Hash)
      sheet if @current_sheet.nil?

      # Most rows give none of these options, so the check is skipped for them.
      options_given = height || hidden || custom_height || collapsed || outline_level
      Elements::AttributeTypes.check!(Elements::Row, { height: height, hidden: hidden, custom_height: custom_height, collapsed: collapsed, outline_level: outline_level }) if options_given
      row_index = @current_row_index
      DslHelpers.validate_row_bounds!(row_index, height, strict_excel_mode: @strict_excel_mode)

      values = DslHelpers.normalize_row_values(values)
      cell_styles = DslHelpers.normalize_row_styles(cell_styles)
      cell_styles = checked_cell_styles(cell_styles) unless cell_styles.nil?
      check_style_name!(row_style, :row_style) unless row_style.nil?

      if @strict_excel_mode
        count = values.length
        count = [count, (cell_styles.rindex(&:itself) || -1) + 1].max if cell_styles.is_a?(Array) && cell_styles.length > 16_384
        raise ArgumentError, "Row contains #{count} columns, exceeding Excel limit of 16_384 columns" if count > 16_384
      end

      if row_style.is_a?(Hash)
        inline_name = "__inline_row_#{row_style.hash}"
        style(inline_name, **row_style) unless @style_name_to_id.key?(inline_name)
        row_style = inline_name
      end
      cell_styles = named_cell_styles(cell_styles) if cell_styles.is_a?(Array) && !cell_styles.equal?(@checked_cell_styles) && cell_styles.any?(Hash)

      effective_outline = outline_level || @current_row_outline_level
      effective_collapsed = collapsed || @current_row_collapsed
      effective_hidden = hidden || @current_row_hidden

      attrs = nil
      if height || effective_hidden || effective_outline || effective_collapsed || custom_height || row_style
        attrs = {}
        attrs[:height] = height if height
        attrs[:hidden] = true if effective_hidden
        attrs[:custom_height] = custom_height.nil? ? !height.nil? : custom_height
        attrs[:collapsed] = true if effective_collapsed
        attrs[:outline_level] = effective_outline if effective_outline
        attrs[:style_index] = row_style if row_style
      end

      write_row_with_dates(row_index, values, cell_styles, row_style, attrs)
      # What the row changes is kept only now that its cells are written, so that a row that raises leaves nothing.
      @current_row_index += 1
      if @strict_excel_mode
        @current_last_index = row_index
        # A copy, because the caller may fill the same Array again for the next row.
        @current_last_values = values.dup
      end
      @current_held_rows[row_index] = values.dup if @current_held_rows.size < HELD_ROWS || @current_checked_rows.key?(row_index)
      if @current_charts && !@current_charts.empty?
        @current_cells ||= {}
        row_num = row_index + 1
        # Read by length and [], as the row writer reads the values (DslHelpers::STREAMED_ROW_READERS).
        values.length.times do |col_idx|
          val = values[col_idx]
          next if val.nil?

          addr = "#{Elements::Cell._column_letter(col_idx)}#{row_num}"
          @current_cells[addr] = DslHelpers.chart_cell_value(val, date1904: @workbook_properties[:date1904])
        end
      end
      start_sheet_entry if !@sheet_entry_started && @current_row_buffer.bytesize >= 65_536
      nil
    end
    # rubocop:enable Style/OptionalBooleanParameter

    def _sheet_skip_rows(count = 1)
      raise ArgumentError, "count must be positive: #{count.inspect}" if !count.is_a?(Integer) || count < 1

      sheet if @current_sheet.nil?
      @current_row_index += count
      nil
    end

    def _sheet_column(index, width: nil, hidden: false, custom_width: nil, outline_level: nil, collapsed: false, best_fit: false, column_style: nil)
      style = column_style
      DslHelpers.check_style_value(:column_style, style, "column") unless style.nil?
      Elements::AttributeTypes.check!(Elements::Column, { width: width, hidden: hidden, custom_width: custom_width, outline_level: outline_level, collapsed: collapsed, best_fit: best_fit })
      raise ArgumentError, "column custom_width: true is not written without width:" if custom_width && width.nil?
      raise ArgumentError, "Column width #{width} must be between 0 and 256 characters (Excel limitation)" if @strict_excel_mode && width && (width.negative? || width > 256)

      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("column")
      indexes = DslHelpers.normalize_column_indices(index)
      ExcelInput.check_columns(indexes) if @strict_excel_mode

      DslHelpers.check_style_name!(style, @style_name_to_id)
      @last_style_index = style if style.is_a?(Integer) && style > @last_style_index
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
      indexes.each do |idx|
        if style_name
          @current_column_style_names[idx] = style_name
        elsif style
          @current_column_style_names.delete(idx)
        end
        position = @current_columns.bsearch_index { |column| column[:index] >= idx } || @current_columns.size
        existing = @current_columns[position]
        existing = nil unless existing && existing[:index] == idx
        if existing
          existing[:width] = width.to_f unless width.nil?
          existing[:custom_width] = custom_width.nil? || custom_width unless custom_width.nil? && width.nil?
          existing[:hidden] = hidden if hidden
          existing[:outline_level] = outline_level unless outline_level.nil?
          existing[:collapsed] = true if collapsed
          existing[:best_fit] = true if best_fit
          if style_id
            existing[:style] = style_id
            @current_row_writer&.set_column_style(idx, style_id)
          end
        else
          entry = { index: idx, width: width&.to_f, hidden: hidden, custom_width: custom_width.nil? ? !width.nil? : custom_width, outline_level: outline_level }
          entry[:collapsed] = true if collapsed
          entry[:best_fit] = true if best_fit
          if style_id
            entry[:style] = style_id
            @current_row_writer&.set_column_style(idx, style_id)
          end
          @current_columns.insert(position, entry)
        end
      end
      nil
    end

    def _sheet_columns
      ensure_sheet_started!
      @current_columns.map do |c|
        if c.is_a?(Elements::Column)
          c
        else
          idx = c[:index]
          style_idx = WorksheetBuilder::PendingRow.numbered_style(c[:style] || c[:style_index])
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
      end.freeze
    end

    def _sheet_group_columns(index, outline_level: 1, collapsed: false, hidden: false, width: nil, column_style: nil)
      hidden ||= true if true.equal?(collapsed)
      _sheet_column(index, outline_level: outline_level, collapsed: collapsed, hidden: hidden, width: width, column_style: column_style)
    end

    #: (?untyped rows, ?outline_level: untyped, ?collapsed: bool, ?hidden: bool) ?{ (StreamWriter) -> void } -> nil
    def _sheet_group_rows(rows = nil, outline_level: 1, collapsed: false, hidden: false)
      Elements::AttributeTypes.check!(Elements::Row, { outline_level: outline_level, collapsed: collapsed, hidden: hidden })
      hidden ||= true if true.equal?(collapsed)
      unless block_given?
        raise ArgumentError, "group_rows needs a block on a stream writer: rows are grouped as they are written. " \
                             "Write the rows of the group inside the block."
      end
      raise ArgumentError, "group_rows with a block groups the rows written in it, and takes no rows, got #{rows.inspect}" unless rows.nil?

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
      nil
    end

    def _sheet_outline_properties(summary_below: nil, summary_right: nil, show_outline_symbols: nil, apply_styles: nil, **opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("outline_properties") unless summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      return Elements::OutlineProperties.new(**@current_sheet_properties.slice(*DslHelpers::OUTLINE_PROPERTY_KEYS)) if summary_below.nil? && summary_right.nil? && show_outline_symbols.nil? && apply_styles.nil? && opts.empty?

      validated = opts.empty? ? {} : DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      props = { summary_below: summary_below, summary_right: summary_right, show_outline_symbols: show_outline_symbols, apply_styles: apply_styles }.compact.merge(validated)
      DslHelpers.check_option_types(:outline_properties, props)
      @current_settings.called(:outline_properties)
      @current_sheet_properties.merge!(props)
      nil
    end

    def _sheet_outline_properties=(opts)
      sheet if @current_sheet.nil?
      h = DslHelpers.given_options("outline_properties=", opts)
      validated = DslHelpers.validate_allowed_keywords(h, allowed: DslHelpers::OUTLINE_PROPERTY_KEYS, context: "outline_properties")
      check_sheet_setting_before_rows!("outline_properties=")
      DslHelpers.check_option_types(:outline_properties, validated)
      @current_sheet_properties = @current_sheet_properties.except(*DslHelpers::OUTLINE_PROPERTY_KEYS).merge(validated.compact)
      @current_settings.assigned(:outline_properties, opts)
      nil
    end

    #: (?Symbol? type, **untyped options) ?{ (ChartBuilder) -> void } -> nil
    def _sheet_chart(type = nil, **options, &)
      sheet if @current_sheet.nil?

      @current_charts << DslHelpers.chart_entry(type, options, sheet: @current_sheet, strict: @strict_excel_mode, &)
      nil
    end

    def _sheet_hyperlink(cell, url = nil, display: nil, tooltip: nil, location: nil)
      cell = DslHelpers.range_ref!(cell, context: "hyperlink")
      sheet if @current_sheet.nil?
      link = DslHelpers.hyperlink_entry(cell, url, { display: display, tooltip: tooltip, location: location })
      ExcelInput.check_length("The tooltip of the link on #{cell}", :tooltip, link[:tooltip]) if @strict_excel_mode
      ExcelInput.check_links(@current_hyperlinks.size + 1) if @strict_excel_mode
      DslHelpers.add_hyperlink(@current_hyperlinks, @current_linked_cells, link)
      nil
    end

    def _sheet_auto_filter
      ensure_sheet_started!
      Elements::Worksheet.new(name: @current_sheet, auto_filter: @current_auto_filter, filter_columns: _sheet_held_as(:filter_columns), sort_state: @current_sort_state).auto_filter
    end

    def _sheet_auto_filter=(filter)
      ensure_sheet_started!
      given = DslHelpers.given_auto_filter(filter)
      range = given.fetch(:ref)
      if @strict_excel_mode
        @current_tables.each { |table| ExcelInput.check_filter(table, range) }
        given[:filter_columns]&.each { |column, criteria| ExcelInput.check_filter_column(column, criteria) }
        ExcelInput.check_sort_state(given.fetch(:sort_state, @current_sort_state), range)
      end
      @current_auto_filter = range
      return unless given.key?(:filter_columns)

      @current_filter_columns = given.fetch(:filter_columns)
      @current_sort_state = given.fetch(:sort_state)
      @current_settings.assigned(:sort_state, @current_sort_state)
    end

    def _sheet_filter_column(col_id, filter)
      sheet if @current_sheet.nil?
      criteria = DslHelpers.filter_criteria(filter)
      ExcelInput.check_filter_column(DslHelpers.filter_column_key(col_id), criteria) if @strict_excel_mode
      DslHelpers.hold_filter_column(@current_filter_columns, col_id, criteria)
      nil
    end

    def _sheet_sort_state(ref = nil, conditions = nil, case_sensitive: false, sort_method: nil, **opts)
      sheet if @current_sheet.nil?
      options = DslHelpers.given_sort_state(ref, conditions, { case_sensitive: case_sensitive, sort_method: sort_method, **opts })
      return (Elements::SortState.new(**@current_sort_state) if @current_sort_state) if options.nil?

      ExcelInput.check_sort_state(options, @current_auto_filter) if @strict_excel_mode
      @current_settings.called(:sort_state)
      @current_sort_state = options
      nil
    end

    def _sheet_sort_state=(opts)
      sheet if @current_sheet.nil?
      if opts.nil?
        @current_sort_state = nil
      else
        h = DslHelpers.given_options("sort_state=", opts)
        validated = DslHelpers.sort_state_keywords(h)
        DslHelpers.validate_enum_fields!(validated, { sort_method: :sort_method })
        options = DslHelpers.sort_state_options(validated)
        ExcelInput.check_sort_state(options, @current_auto_filter) if @strict_excel_mode
        @current_sort_state = options
      end
      @current_settings.assigned(:sort_state, opts)
      nil
    end

    def _sheet_data_validation(sqref = nil, **opts, &)
      sheet if @current_sheet.nil?
      normalized_list = DslHelpers.normalize_data_validation(sqref, **opts, &)
      ExcelInput.check_data_validation(normalized_list) if @strict_excel_mode
      @current_data_validations.concat(normalized_list)
      nil
    end

    def _sheet_conditional_format(sqref = nil, **opts, &)
      sheet if @current_sheet.nil?
      normalized_list = DslHelpers.normalize_conditional_format(sqref, **opts, &)
      problem = DslHelpers.rule_format_problem(normalized_list[0])
      raise ArgumentError, problem if problem

      ExcelInput.check_conditional_format(normalized_list) if @strict_excel_mode
      @current_conditional_formats.concat(normalized_list)
      nil
    end

    #: (?(String | Symbol)? ref, ?columns: untyped, ?name: (String | Symbol)?, ?display_name: (String | Symbol)?, **untyped opts) ?{ (TableBuilder) -> void } -> nil
    def _sheet_table(ref = nil, columns: nil, name: nil, display_name: nil, **opts)
      sheet if @current_sheet.nil?
      opts = opts.dup
      columns = DslHelpers.given_table_columns(columns)
      if block_given?
        ref = DslHelpers.second_range(DslHelpers.range_ref!(ref, context: "table"), opts.delete(:ref), "table") { |given| DslHelpers.range_ref!(given, context: "table") } if ref
        builder = TableBuilder.new(ref, columns: columns, name: name, display_name: display_name, **opts)
        yield builder
        opts = builder.to_h
        # The builder starts with what was given, so that what it holds is what the block leaves.
        ref, columns, name, display_name = %i[ref columns name display_name].map { |key| opts.delete(key) }
      end
      ref ||= opts.delete(:ref)
      raise ArgumentError, "table ref must be provided" unless ref
      raise ArgumentError, "table columns must be provided" if columns.nil?

      tbl = DslHelpers.normalize_table_options(ref, columns: columns, name: name, display_name: display_name, **opts)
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
        end
        ExcelInput.check_table(tbl, @current_auto_filter)
        DslHelpers.register_table_names!(tbl, @seen_table_names, @seen_table_display_names)
        @current_table_index.add(tbl[:ref], bounds) if bounds
        ExcelInput.checked_rows(tbl).each { |row| @current_checked_rows[row] = true }
      end
      @current_tables << tbl
      nil
    end

    def _sheet_pivot_table(source_ref = nil, row_fields:, data_fields:, column_fields: nil, page_fields: nil, destination: nil, name: nil, field_names: nil, items: nil, **opts)
      sheet if @current_sheet.nil?
      entry = DslHelpers.normalize_pivot_table_options(
        source_ref,
        row_fields: row_fields, data_fields: data_fields, column_fields: column_fields, page_fields: page_fields,
        destination: destination, name: name, field_names: field_names, items: items, **opts
      ) { |name_of_sheet, row| pivot_header(@current_sheet, name_of_sheet, row) }
      ExcelInput.check_pivot_table(entry) if @strict_excel_mode
      hold_pivot_header(entry)
      @current_pivot_tables ||= []
      @current_pivot_tables << entry
      nil
    end

    def _sheet_comment(cell, text, author: "Author", visible: false,
                       from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                       to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
      cell = DslHelpers.cell_ref!(cell, context: "comment")
      cm = DslHelpers.comment_entry(
        cell, text, { author: author, visible: visible, from_column: from_column, from_column_offset: from_column_offset, from_row: from_row, from_row_offset: from_row_offset,
                      to_column: to_column, to_column_offset: to_column_offset, to_row: to_row, to_row_offset: to_row_offset }
      )
      sheet if @current_sheet.nil?
      ExcelInput.check_comment(cm, @current_commented_cells) if @strict_excel_mode
      @current_comments << cm
      nil
    end

    def _sheet_threaded_comment(cell, text, author: "Author", created: nil, id: nil, parent_id: nil, resolved: false, author_id: nil, provider_id: nil)
      ref_str = DslHelpers.cell_ref!(cell, context: "threaded_comment")
      sheet if @current_sheet.nil?
      entry = DslHelpers.threaded_comment_entry(
        ref_str, text, { author: author, created: created, id: id, parent_id: parent_id, resolved: resolved,
                         author_id: author_id, provider_id: provider_id }
      )
      ExcelInput.check_threaded_comment(entry, @current_threads, @current_commented_cells) if @strict_excel_mode
      @current_threaded_comments << entry
      nil
    end

    def _sheet_sparkline_group(sparklines:, type: nil, **opts)
      sheet if @current_sheet.nil?
      validated = DslHelpers.normalize_sparkline_colors!(
        DslHelpers.validate_enum_fields!(
          DslHelpers.sparkline_group_keywords(opts),
          DslHelpers::SPARKLINE_GROUP_ENUMS
        )
      )
      sparklines = DslHelpers.sparklines_of_sheet(DslHelpers.sparkline_entries(sparklines), @current_sheet)
      DslHelpers.check_sparkline_parts(sparklines)
      ExcelInput.check_sparklines(sparklines) if @strict_excel_mode
      group = { sparklines: sparklines }
      group[:type] = Elements::Enums.normalize_input!(:sparkline_type, type || :line, name: :type)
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

      pane = DslHelpers.freeze_pane_attributes(row: row, column: column, top_left_cell: top_left_cell, active_pane: active_pane)
      ExcelInput.check_freeze_pane(pane) if @strict_excel_mode
      DslHelpers.check_panes(pane, @current_split_pane)
      @current_settings.called(:freeze_pane)
      @current_freeze_pane = pane
      nil
    end

    def _sheet_freeze_pane=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("freeze_pane=")
      unless opts.nil?
        attributes = opts.is_a?(Hash) && opts.key?(:col) ? { column: opts[:col] }.merge(opts.except(:col)) : opts
        attributes = DslHelpers.setting_attributes(Elements::FreezePane, attributes, "freeze_pane=")
        pane = DslHelpers.freeze_pane_attributes(**attributes.except(:state))
        ExcelInput.check_freeze_pane(pane) if @strict_excel_mode
      end
      DslHelpers.check_panes(pane, @current_split_pane)
      @current_freeze_pane = pane
      @current_settings.assigned(:freeze_pane, opts)
      nil
    end

    def _sheet_split_pane(x_split: nil, y_split: nil, top_left_cell: nil, active_pane: nil)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("split_pane") unless x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
      if x_split.nil? && y_split.nil? && top_left_cell.nil? && active_pane.nil?
        return @current_split_pane ? Elements::SplitPane.new(**@current_split_pane) : nil
      end

      pane = DslHelpers.split_pane_attributes(x_split: x_split, y_split: y_split, top_left_cell: top_left_cell, active_pane: active_pane)
      DslHelpers.check_panes(@current_freeze_pane, pane)
      @current_settings.called(:split_pane)
      @current_split_pane = pane
      nil
    end

    def _sheet_split_pane=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("split_pane=")
      pane = DslHelpers.split_pane_attributes(**DslHelpers.setting_attributes(Elements::SplitPane, opts, "split_pane=")) unless opts.nil?
      DslHelpers.check_panes(@current_freeze_pane, pane)
      @current_split_pane = pane
      @current_settings.assigned(:split_pane, opts)
      nil
    end

    def _sheet_selection(active_cell = nil, sqref: nil, pane: nil)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("selection")
      raise ArgumentError, "selection takes a cell, sqref:, or pane:; use selections to read what the sheet has" if active_cell.nil? && sqref.nil? && pane.nil?

      active_cell, sqref = DslHelpers.selection_refs(active_cell, sqref)
      sel = { active_cell: active_cell, sqref: sqref }
      sel[:pane] = Elements::Enums.normalize_input!(:pane, pane, name: :pane) if pane
      @current_selection = DslHelpers.with_selection(@current_selection, sel)
      nil
    end

    def _sheet_selection=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("selection=")
      @current_selection = case opts
                           when nil then nil
                           when Array then opts.map { |spec| DslHelpers.selection_attributes(spec) }
                           else DslHelpers.selection_attributes(opts)
                           end
      nil
    end

    def _sheet_page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      sheet if @current_sheet.nil?
      if left.nil? && right.nil? && top.nil? && bottom.nil? && header.nil? && footer.nil?
        return @current_page_margins ? Elements::PageMargins.new(**@current_page_margins) : nil
      end

      margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(
        DslHelpers.normalize_page_margins(
          left: left, right: right, top: top, bottom: bottom, header: header, footer: footer
        )
      )
      @current_settings.called(:page_margins)
      @current_page_margins = margins
      nil
    end

    def _sheet_page_margins=(opts)
      sheet if @current_sheet.nil?
      if opts.nil?
        @current_page_margins = nil
      else
        h = DslHelpers.given_options("page_margins=", opts)
        @current_page_margins = DslHelpers::DEFAULT_PAGE_MARGINS.merge(DslHelpers.normalize_page_margins(**h))
      end
      @current_settings.assigned(:page_margins, opts)
      nil
    end

    def _sheet_page_setup(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("page_setup with fit_to_width or fit_to_height") if opts.key?(:fit_to_width) || opts.key?(:fit_to_height)
      return Elements::PageSetup.new(**@current_page_setup) if opts.empty?

      validated = DslHelpers.page_setup_attributes(opts)
      ExcelInput.check_page_setup(validated) if @strict_excel_mode
      @current_settings.called(:page_setup)
      @current_page_setup.merge!(validated)
      @current_sheet_properties[:fit_to_page] = true if (validated.key?(:fit_to_width) || validated.key?(:fit_to_height)) && !@current_sheet_properties.key?(:fit_to_page)
      nil
    end

    def _sheet_page_setup=(opts)
      sheet if @current_sheet.nil?
      validated = DslHelpers.page_setup_attributes(opts)
      ExcelInput.check_page_setup(validated) if @strict_excel_mode
      if (validated[:fit_to_width] || validated[:fit_to_height]) && !@current_sheet_properties.key?(:fit_to_page)
        raise ArgumentError, "fit_to_width: and fit_to_height: of page_setup= after the first row of a sheet have no effect; give them before it" if @current_row_index.positive?

        @current_sheet_properties[:fit_to_page] = true
      end
      @current_page_setup = validated
      @current_settings.assigned(:page_setup, opts)
      nil
    end

    def _sheet_header_footer(**opts)
      sheet if @current_sheet.nil?
      return Elements::HeaderFooter.new(**@current_header_footer) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::HeaderFooter, opts)
      ExcelInput.check_header_footer(validated) if @strict_excel_mode
      DslHelpers.check_shown_header_footer(validated, opts)
      @current_settings.called(:header_footer)
      @current_header_footer.merge!(validated)
      nil
    end

    def _sheet_header_footer=(opts)
      sheet if @current_sheet.nil?
      opts = DslHelpers.given_options("header_footer=", opts) unless opts.is_a?(Elements::HeaderFooter)
      validated = DslHelpers.validate_strict_keywords(Elements::HeaderFooter, opts)
      ExcelInput.check_header_footer(validated) if @strict_excel_mode
      DslHelpers.check_shown_header_footer(validated, opts)
      @current_header_footer = validated
      @current_settings.assigned(:header_footer, opts)
      nil
    end

    def _sheet_print_options(**opts)
      sheet if @current_sheet.nil?
      return Elements::PrintOptions.new(**@current_print_options) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::PrintOptions, opts)
      @current_settings.called(:print_options)
      @current_print_options.merge!(validated)
      nil
    end

    def _sheet_print_options=(opts)
      sheet if @current_sheet.nil?
      h = DslHelpers.given_options("print_options=", opts)
      @current_print_options = DslHelpers.validate_strict_keywords(Elements::PrintOptions, h)
      @current_settings.assigned(:print_options, opts)
      nil
    end

    def _sheet_sheet_protection(**opts)
      sheet if @current_sheet.nil?
      if opts.empty?
        @current_sheet_protection ? Elements::SheetProtection.new(**@current_sheet_protection) : nil
      else
        protection = DslHelpers.normalize_protection_options(opts, element_class: Elements::SheetProtection)
        @current_settings.called(:sheet_protection)
        @current_sheet_protection = protection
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
        h = DslHelpers.given_options("sheet_protection=", opts)
        @current_sheet_protection = DslHelpers.normalize_protection_options(h, element_class: Elements::SheetProtection)
      end
      @current_settings.assigned(:sheet_protection, opts)
      nil
    end

    def _sheet_image(file_data, extension: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts)
      bytes = DslHelpers.read_image_bytes(file_data, context: "image")
      final_ext, opts = DslHelpers.image_file(bytes, extension, opts)
      opts[:src_rect] = opts[:src_rect]&.to_h if opts.key?(:src_rect)
      sheet if @current_sheet.nil?
      img = {
        file_data: bytes, extension: final_ext, name: "",
        from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0,
        edit_as: :one_cell
      }
      img = DslHelpers.place_drawing!(:image, img.merge(opts))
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
        DslHelpers.reject_removed_keywords(data, { removed: { ext: :extension, file_data: :data } }, "background_image")
        inferred_ext = data[:extension] || (data[:filename] && File.extname(data[:filename].to_s).delete_prefix("."))
        data = data[:data]
      when Elements::Image
        inferred_ext = File.extname(data.filename).delete_prefix(".").downcase
        data = data.data
      when Elements::BackgroundImage
        inferred_ext = data.extension
        data = data.data
      end

      bytes = DslHelpers.read_image_bytes(data, context: "background_image")
      final_ext, mime = DslHelpers.normalize_image_format(bytes, extension: inferred_ext, context: "background_image")
      DslHelpers.warn_rejected_value("keyword :content_type for background_image is not written to the file; the data gives #{mime.inspect}") if val.is_a?(Hash) && ![nil, mime].include?(val[:content_type])

      @current_background_image = Elements::BackgroundImage.new(
        data: bytes,
        extension: final_ext,
        filename: "background.#{final_ext}",
        content_type: mime
      )
      val
    end

    def _sheet_header_footer_image(data, position: :left_header, extension: nil, width: nil, height: nil)
      normalized = DslHelpers.normalize_header_footer_image(data, position: position, extension: extension, width: width, height: height)
      sheet if @current_sheet.nil?
      @current_header_footer_images << normalized
      nil
    end

    def _sheet_shape(preset: :rect, text: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, **opts)
      opts = opts.empty? ? {} : DslHelpers.shape_keywords(opts)
      preset = DslHelpers.shape_preset(preset, opts[:custom_geometry])
      sheet if @current_sheet.nil?
      shape_data = {
        preset: preset, text: text,
        from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
        from_column_offset: 0, from_row_offset: 0, to_column_offset: 0, to_row_offset: 0
      }
      shape_data[:name] = opts.delete(:name) || "Shape #{@current_shapes.size + 1}"
      shape_data = DslHelpers.place_drawing!(:shape, shape_data.merge(opts.compact))
      @current_shapes << Elements::Shape.new(**DslHelpers.given_shape(shape_data, "shape"))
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
      ExcelInput.check_length("The code_name of a sheet", :code_name, validated[:code_name]) if @strict_excel_mode
      @current_settings.called(:sheet_properties)
      @current_sheet_properties.merge!(validated)
      nil
    end

    def _sheet_sheet_properties=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_properties=")
      h = DslHelpers.given_options("sheet_properties=", opts)
      validated = DslHelpers.normalize_sheet_properties_options(h)
      ExcelInput.check_length("The code_name of a sheet", :code_name, validated[:code_name]) if @strict_excel_mode
      @current_sheet_properties = validated
      @current_settings.assigned(:sheet_properties, opts)
      nil
    end

    def _sheet_sheet_view(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_view") unless opts.empty?
      return Elements::SheetView.new(**@current_sheet_view) if opts.empty?

      attributes = DslHelpers.sheet_view_attributes(opts)
      @current_settings.called(:sheet_view)
      @current_sheet_view.merge!(attributes)
      nil
    end

    def _sheet_sheet_view=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_view=")
      h = DslHelpers.given_options("sheet_view=", opts)
      @current_sheet_view = DslHelpers.sheet_view_attributes(h)
      @current_settings.assigned(:sheet_view, opts)
      nil
    end

    def _sheet_sheet_format(**opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_format") unless opts.empty?
      return Elements::SheetFormat.new(**@current_sheet_format) if opts.empty?

      attributes = DslHelpers.sheet_format_attributes(@current_sheet_format, opts)
      @current_settings.called(:sheet_format)
      @current_sheet_format = attributes
      nil
    end

    def _sheet_sheet_format=(opts)
      sheet if @current_sheet.nil?
      check_sheet_setting_before_rows!("sheet_format=")
      @current_sheet_format = DslHelpers.sheet_format_attributes({}, opts)
      @current_settings.assigned(:sheet_format, opts)
      nil
    end

    def _sheet_row_break(row_index)
      sheet if @current_sheet.nil?
      DslHelpers.check_break(:row_break, row_index, MAX_ROW)
      ExcelInput.check_breaks("row", @current_row_breaks.size + 1) if @strict_excel_mode
      @current_row_breaks << { id: row_index, max: 16_383, manual: true }
      nil
    end

    def _sheet_column_break(col)
      col_index = Elements::Cell._column_index(col)
      sheet if @current_sheet.nil?
      DslHelpers.check_break(:column_break, col_index, MAX_COLUMN)
      ExcelInput.check_breaks("column", @current_col_breaks.size + 1) if @strict_excel_mode
      @current_col_breaks << { id: col_index, max: 1_048_575, manual: true }
      nil
    end

    def _sheet_protected_range(name, sqref, password: nil, **opts)
      sheet if @current_sheet.nil?
      sqref = DslHelpers.second_range(DslHelpers.sqref!(sqref, context: "protected_range"), opts[:sqref], "protected_range") do |given|
        DslHelpers.sqref!(given, context: "protected_range")
      end
      name = DslHelpers.given_name("the name of a protected range", name)
      entry = { name: name, sqref: sqref }
      entry[:password] = password if password
      entry.merge!(opts.except(:sqref))
      held = DslHelpers.normalize_protection_options(entry, element_class: Elements::ProtectedRange)
      ExcelInput.check_protected_range(name, @current_protected_names) if @strict_excel_mode
      @current_protected_ranges << held
      nil
    end

    def _sheet_cell_watch(ref)
      sheet if @current_sheet.nil?
      @current_cell_watches << DslHelpers.cell_ref!(ref, context: "cell_watch")
      nil
    end

    def _sheet_ignored_error(sqref, **opts)
      sheet if @current_sheet.nil?
      sqref = DslHelpers.sqref!(sqref, context: "ignored_error")
      entry = DslHelpers.check_option_types(:ignored_error, DslHelpers.validate_strict_keywords(Elements::IgnoredError, opts.merge(sqref: sqref)))
      DslHelpers.check_ignored_error(sqref, opts)
      @current_ignored_errors << entry
      nil
    end

    def _sheet_ignored_errors
      @current_ignored_errors.map { |ie| ie.is_a?(Elements::IgnoredError) ? ie : Elements::IgnoredError.new(**ie) }.freeze
    end

    # Returns what a built worksheet holds under +reader+ for the values the stream keeps for the current sheet.
    #: (Symbol reader) -> untyped
    def _sheet_held_as(reader)
      held = case reader
             when :merged_cells then @current_merge_cells
             when :hyperlinks then DslHelpers.held_hyperlinks(@current_hyperlinks)
             when :tables then @current_tables
             when :data_validations then @current_data_validations
             when :conditional_formats then @current_conditional_formats
             when :comments then @current_comments
             when :threaded_comments then @current_threaded_comments
             when :sparkline_groups then @current_sparkline_groups
             when :pivot_tables then @current_pivot_tables.each_with_index.map { |pivot, index| DslHelpers.held_pivot_table(pivot, @current_sheet, index + 1) }
             when :row_breaks then @current_row_breaks
             when :column_breaks then @current_col_breaks
             when :protected_ranges then @current_protected_ranges
             when :cell_watches then @current_cell_watches
             when :filter_columns then DslHelpers.placed_filter_columns(@current_filter_columns, @current_auto_filter)
             when :selections then [@current_selection].flatten.compact
             end
      Elements::Worksheet.new(name: @current_sheet, reader => held).public_send(reader)
    end

    def _sheet_phonetic_properties
      sheet if @current_sheet.nil?
      return nil unless @current_phonetic_properties

      @current_phonetic_properties.is_a?(Elements::PhoneticProperties) ? @current_phonetic_properties : Elements::PhoneticProperties.new(**@current_phonetic_properties)
    end

    def _sheet_phonetic_properties=(spec)
      sheet if @current_sheet.nil?
      @current_phonetic_properties = if spec.nil?
                                       nil
                                     else
                                       WorksheetBuilder.normalize_phonetic_properties(spec)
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
      DslHelpers.check_flag("fit_to_page=", enabled) unless enabled.nil?
      val = enabled ? true : false
      @current_sheet_properties[:fit_to_page] = val
      val
    end

    def _sheet_sheet_calc_properties(**opts)
      sheet if @current_sheet.nil?
      return @current_sheet_calc_pr && Elements::SheetCalculationProperties.new(**@current_sheet_calc_pr) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::SheetCalculationProperties, opts)
      @current_settings.called(:sheet_calculation_properties)
      @current_sheet_calc_pr = (@current_sheet_calc_pr || {}).merge(validated)
      nil
    end

    def _sheet_sheet_calc_properties=(spec)
      sheet if @current_sheet.nil?
      @current_sheet_calc_pr = (DslHelpers.validate_strict_keywords(Elements::SheetCalculationProperties, spec) unless spec.nil?)
      @current_settings.assigned(:sheet_calculation_properties, spec)
      spec
    end

    # Adds a defined name. +reference+ holds what {DslHelpers.normalize_defined_name_value} takes.
    #: (untyped name, untyped value, (String | Integer)? local_sheet, untyped hidden, untyped comment, **untyped reference) -> void
    def add_defined_name(name, value, local_sheet, hidden, comment, **reference)
      check_open!
      DslHelpers.check_option_types(:defined_name, { hidden: hidden, sheet: reference[:sheet], comment: comment })
      name = Ooxml::Utils.utf8_text(name.to_s) if name.is_a?(String) || name.is_a?(Symbol)
      if @strict_excel_mode
        DslHelpers.validate_defined_name!(name)
        key = DslHelpers.defined_name_key!(name, local_sheet, @defined_name_keys)
      end
      normalized_val = DslHelpers.normalize_defined_name_value(value, **reference)
      ExcelInput.check_formulas("the defined name #{name}", normalized_val, :name) if @strict_excel_mode
      ExcelInput.check_length("The comment of the defined name #{name}", :name_comment, comment) if @strict_excel_mode
      entry = { name: name, value: normalized_val, hidden: hidden }
      entry[local_sheet.is_a?(Integer) ? :local_sheet_id : :local_sheet_name] = local_sheet if local_sheet
      entry[:comment] = Ooxml::Utils.utf8_text(comment.to_s) if comment
      @defined_names << entry
      @defined_name_keys[key] = true if key
      nil
    end

    # Writes a row with the styles that its dates and times need.
    #: (Integer row_index, untyped values, untyped cell_styles, untyped row_style, Hash[Symbol, untyped]? attrs) -> void
    def write_row_with_dates(row_index, values, cell_styles, row_style, attrs)
      @dated_values = values
      @dated_cell_styles = cell_styles
      @dated_row_style = row_style
      @current_row_writer.write_row_values(row_index, values, styles: cell_styles, style_map: @style_name_to_id, shared_strings: @shared_strings_writer, attrs: attrs)
      @dated_values = nil
    rescue StandardError
      # The styles have the same numbers whether the caller goes on after a row that raises or not.
      register_date_styles
      raise
    end

    # Returns the cell styles of a row, whose names are checked, as an Array that the caller cannot change.
    # Rows often have the styles of a row before, for which the same Array is returned. It has copies of the
    # names, as the caller may change the Array or a name for the next row.
    #: (untyped cell_styles) -> untyped
    def checked_cell_styles(cell_styles)
      checked = @checked_cell_styles
      return checked if checked && cell_styles.eql?(checked)

      held = @held_cell_styles[cell_styles] if cell_styles.is_a?(Array)
      return @checked_cell_styles = held if held

      check_style_names!(cell_styles)
      return cell_styles if !cell_styles.is_a?(Array) || cell_styles.any?(Hash)

      hold_cell_styles(cell_styles)
    end

    # Returns the cell styles of a row with a name for each style that is given as a Hash.
    #: (Array[untyped] cell_styles) -> Array[untyped]
    def named_cell_styles(cell_styles)
      names = cell_styles.map do |cell_style|
        next cell_style unless cell_style.is_a?(Hash)

        inline_cell_name = "__inline_#{cell_style.hash}"
        style(inline_cell_name, **cell_style) unless @style_name_to_id.key?(inline_cell_name)
        inline_cell_name
      end
      @held_cell_styles[names] || hold_cell_styles(names)
    end

    # Holds a copy of the cell styles of a row, and returns it.
    #: (Array[untyped] cell_styles) -> Array[untyped]
    def hold_cell_styles(cell_styles)
      checked = cell_styles.map { |style| style.frozen? ? style : style.dup.freeze }.freeze
      if (@held_cell_styles_size += checked.size) > HELD_CELL_STYLES
        @held_cell_styles.clear
        @held_cell_styles_size = checked.size
      end
      @checked_cell_styles = @held_cell_styles[checked] = checked
    end

    # Drops what is known of the styles of rows and cells, after a name got another style.
    #: () -> void
    def forget_cell_styles
      # Column styles of the current sheet that use the name resolve to the new id.
      @current_row_writer&.forget_style_ids
      @checked_cell_styles = nil
      @held_cell_styles.clear
      @held_cell_styles_size = 0
    end

    # Raises ArgumentError for any cell style name that has not been defined.
    #: (untyped cell_styles) -> void
    def check_style_names!(cell_styles)
      if cell_styles.is_a?(Array)
        cell_styles.each { |name| check_style_name!(name, :cell_styles) unless name.nil? }
      else
        check_style_name!(cell_styles, :cell_styles)
      end
    end

    # Raises ArgumentError if +name+ is a style name that has not been defined. Defined
    # names return before DslHelpers.check_style_name!, whose Symbol#to_s allocates a
    # String for every styled cell.
    #: (untyped name, Symbol key) -> void
    def check_style_name!(name, key)
      return if name.is_a?(Symbol) ? @style_name_to_id.key?(name.name) : name.is_a?(String) && @style_name_to_id.key?(name)

      DslHelpers.check_style_value(key, name, "row")
      DslHelpers.check_style_name!(name, @style_name_to_id)
      @last_style_index = name if name.is_a?(Integer) && name > @last_style_index
    end

    # Raises when a setting that StreamWriter writes at the start of the sheet comes after
    # rows (or skipped rows) of the sheet, where it could no longer be written (ADR 0058).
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

    # Returns the style id of a cell with a date or a time. A style without a number format has a variant with the
    # default one, which the cell gets. The worksheet writer calls this for the first such value of a style.
    #
    # style_name is the style of the cell or the row as it is given. column_index is given instead when the style
    # comes from the column, which keeps the id that its style name had when the column was styled, while a date in
    # it has the current style of that name.
    #: (untyped value, Integer? style_id, untyped style_name, Integer? column_index, bool result) -> Integer?
    def date_style_id(value, style_id, style_name, column_index, result)
      register_date_styles
      style_name = @current_column_style_names[column_index] if column_index
      # A Time-like value says that it is a Time, so is_a? does not tell the two apart.
      real = value.is_a?(Date) || Time === value # rubocop:disable Style/CaseEquality
      return style_id && time_like_style_id(style_id, column_index && style_name) unless real || result

      # The index of a style given for the column does not count for the result of a formula.
      return nil if result && column_index && style_name.nil?
      return style_id unless style_name.is_a?(String) || style_name.is_a?(Symbol)

      name = style_name.to_s
      variant_name, = DslHelpers.date_style_variant(value, name, @styles[name])
      return @style_name_to_id.fetch(variant_name) if variant_name

      (column_index && @style_name_to_id[name]) || style_id
    end

    # Registers the variants of styles that the dates and times of the row that is written need, in the order of
    # the cells and before those of its other values, which are registered as they are written. This runs only for
    # a row with the first date of a style, as most rows have no new one.
    #: () -> void
    def register_date_styles
      values = @dated_values
      return if values.nil?

      @dated_values = nil
      cell_styles = @dated_cell_styles
      values.length.times do |index|
        value = values[index]
        result = value.is_a?(Elements::Formula)
        value = value.cached_value if result
        # The style of a Time-like value that is no result is registered when it is written, see {time_like_style_id}.
        next unless value.is_a?(Date) || (result ? value.is_a?(Time) : Time === value) # rubocop:disable Style/CaseEquality

        style_name = cell_styles.is_a?(Array) ? cell_styles[index] : cell_styles
        style_name = @dated_row_style.nil? ? @current_column_style_names[index] : @dated_row_style if style_name.nil?
        next unless style_name.is_a?(String) || style_name.is_a?(Symbol)

        name = style_name.to_s
        variant_name, number_format = DslHelpers.date_style_variant(value, name, @styles[name])
        register_style_variant(variant_name, name, number_format) if variant_name && !@style_name_to_id.key?(variant_name)
      end
    end

    # Registers the style +name+ with a number format under another name.
    #: (String variant_name, String name, String number_format) -> Integer
    def register_style_variant(variant_name, name, number_format)
      variant = @styles.fetch(name).with_number_format(variant_name, number_format)
      @styles[variant_name] = variant
      @style_name_to_id[variant_name] = variant.register_with(@style_writer, cell_style_format_id: DslHelpers.named_xf_id(variant_name, @named_xf_ids))
    end

    # The style id for a Time-like value (see Ooxml::WorksheetWriter::TimeLike) in a cell whose style id is style_id:
    # the date-time variant of that style when the style has no number format, and style_id otherwise. The name of
    # the style is looked up by the id, except for the style of a column, see {date_style_id}.
    #: (Integer style_id, String? column_style_name) -> Integer
    def time_like_style_id(style_id, column_style_name)
      style_name = column_style_name || @style_name_to_id.key(style_id)
      style_builder = style_name && @styles[style_name]
      return style_id if style_builder.nil?
      return @style_name_to_id.fetch(style_name, style_id) if style_builder.number_format

      variant_name = "#{style_name}__xlsxrb_time"
      @style_name_to_id.fetch(variant_name) { register_style_variant(variant_name, style_name, DslHelpers::TIME_NUMBER_FORMAT) }
    end

    #: (untyped name) -> Integer?
    def register_default_date_style(name)
      number_format = DEFAULT_DATE_STYLES[name]
      return nil unless number_format

      style_builder = StyleBuilder.new(name)
      style_builder.__send__(:apply_options_internal!, number_format: number_format)
      @styles[name] = style_builder
      @style_name_to_id[name] = style_builder.register_with(@style_writer)
    end

    def ensure_sheet_started!
      sheet if @current_sheet.nil?
    end

    #: ((String | Symbol)? range, ?sheet: String?) -> String?
    def set_print_area(range, sheet: nil)
      range = DslHelpers.print_area!(range) unless range.nil?
      sheet_name = sheet || @current_sheet || "Sheet1"
      @current_print_area = Elements.frozen_value(range) if sheet_name == @current_sheet
      DslHelpers.remove_defined_name(@defined_names, @defined_name_keys, "_xlnm.Print_Area", sheet_name)
      defined_name("_xlnm.Print_Area", DslHelpers.print_area_formula(sheet_name, range), scope: sheet_name) if range
      range
    end

    #: (sheet: String) -> String?
    def _sheet_print_area(sheet:)
      if sheet == @current_sheet
        @current_print_area
      else
        dn = @defined_names.find { |d| d[:name] == "_xlnm.Print_Area" && d[:local_sheet_name] == sheet }
        dn ? DslHelpers.reference_areas(dn[:value]).join(",").freeze : nil
      end
    end

    #: (sheet: String, ?rows: (String | Integer | Range[Integer])?, ?columns: (String | Integer | Symbol | Range[untyped])?) -> (Elements::PrintTitles | nil)
    def _sheet_print_titles(sheet:, rows: nil, columns: nil)
      if rows.nil? && columns.nil?
        return nil unless @current_print_titles

        return Elements::PrintTitles.new(rows: @current_print_titles[:rows], columns: @current_print_titles[:columns])
      end

      titles = { **@current_print_titles.to_h, **DslHelpers.print_titles_options(rows: rows, columns: columns) }
      @current_settings.called(:print_titles)
      hold_print_titles(sheet, titles)
      nil
    end

    #: (Hash[Symbol, untyped] opts) -> void
    def _sheet_print_titles=(opts)
      hold_print_titles(@current_sheet, DslHelpers.print_titles_options(**opts))
      @current_settings.assigned(:print_titles, opts)
      nil
    end

    # Holds +titles+ as the print titles of a sheet, and as the defined name that stands for them in a file. Without any, it has none.
    #: (untyped sheet, Hash[Symbol, String] titles) -> void
    def hold_print_titles(sheet, titles)
      @current_print_titles = titles.empty? ? nil : titles
      DslHelpers.remove_defined_name(@defined_names, @defined_name_keys, "_xlnm.Print_Titles", sheet)
      defined_name("_xlnm.Print_Titles", DslHelpers.print_titles_formula(sheet, titles[:rows], titles[:columns]), scope: sheet) if @current_print_titles
    end

    #: (untyped names, untyped sheets) -> untyped
    def resolve_defined_names(names, sheets)
      DslHelpers.resolve_defined_names(names, sheets.map { |s| s[:name] })
    end

    # Checks the header cells and the totals cells of the tables. A table is often given after its
    # rows, which the stream has written by then, so the first ones and the last one are held for this;
    # a row between them is checked when its table is given before it.
    #: () -> void
    def check_table_cells
      values = lambda do |row|
        next [] if row >= @current_row_index

        held = @current_held_rows[row] || (@current_last_values if row == @current_last_index)
        # The values are held as they were given, and a Symbol is written as a text.
        held&.map { |value| value.is_a?(Symbol) ? value.name : value }
      end
      @current_tables.each do |table|
        ExcelInput.check_table_header(table, &values)
        ExcelInput.check_table_totals(table, &values)
      end
    end

    # Returns the values of a row for the header of a pivot table on the sheet +own+: of the sheet with
    # a name, or of its own for nil. nil stands for a row that the stream has written and not kept.
    #: (String own, String? name, Integer row_index) -> Array[untyped]?
    def pivot_header(own, name, row_index)
      key = DslHelpers.excel_name_key(name || own)
      held, written = if current_sheet?(key)
                        [@current_held_rows, @current_row_index]
                      else
                        @held_sheets[key]
                      end
      held[row_index] || (row_index < written ? nil : []) if held && written
    end

    # Whether +key+ is the name of the current sheet, in the form in which Excel compares names.
    #: (String key) -> bool
    def current_sheet?(key)
      @current_sheet ? DslHelpers.excel_name_key(@current_sheet) == key : false
    end

    # Returns a setting of the sheet without the values that a file means without them, as a built workbook has it, or
    # nil if nothing is left.
    #: (untyped klass, Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]?
    def written_setting(klass, held)
      return if held.empty?

      kept = DslHelpers.without_defaults(klass.new(**held)).to_h
      kept unless kept.empty?
    end

    # Keeps the header of a pivot table when its row comes later on this sheet.
    #: (Hash[Symbol, untyped] pivot) -> void
    def hold_pivot_header(pivot)
      name, row = DslHelpers.pivot_source_header(pivot[:source_ref])
      @current_checked_rows[row] = true if row && (name.nil? || current_sheet?(DslHelpers.excel_name_key(name)))
    end

    # Names the fields of the pivot tables that were given before the header of their source. Their
    # parts are written last, so the source can be on a sheet that comes after them.
    #: () -> void
    def name_pivot_fields
      @sheets.each do |sheet|
        sheet[:pivot_tables]&.map!&.with_index(1) do |pivot, number|
          names = DslHelpers.pivot_header_names(pivot[:source_ref]) { |name, row| pivot_header(sheet[:name], name, row) }
          pivot = DslHelpers.named_pivot_table(pivot, names) if names && !pivot[:field_names]
          ExcelInput.check_pivot_names(pivot, names) if @strict_excel_mode
          DslHelpers.held_pivot_table(pivot, sheet[:name], number)
        end
      end
    end

    #: () -> (nil | untyped)
    def flush_current_sheet
      return unless @current_sheet

      DslHelpers.check_filter_columns(@current_filter_columns, @current_auto_filter)
      filter_columns = DslHelpers.placed_filter_columns(@current_filter_columns, @current_auto_filter)
      if @strict_excel_mode
        check_table_cells
        ExcelInput.check_selections(@current_selection, @current_freeze_pane, @current_split_pane)
        @format_indexes.concat(
          ExcelInput.format_indexes(rules: @current_conditional_formats, tables: @current_tables, filters: filter_columns, sort_state: @current_sort_state)
        )
      end
      # Normalize conditional formatting rules and record differential_formats in @differential_formats
      unless @current_conditional_formats.empty?
        @differential_formats ||= []
        @dxf_places ||= {}
        @current_conditional_formats = @current_conditional_formats.map do |rule|
          next rule if rule[:differential_format_id]

          normalized = rule.dup
          dxf = normalized.delete(:differential_format) || DslHelpers.extract_dxf_from_rule!(normalized)
          next normalized if dxf.nil? || dxf.empty?

          dxf_id = @dxf_places[dxf]
          unless dxf_id
            @differential_formats << dxf
            dxf_id = @dxf_places[dxf] = @differential_formats.size - 1
          end
          normalized[:differential_format_id] = dxf_id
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
        filter_columns: filter_columns,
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
        filter_columns: filter_columns.empty? ? nil : filter_columns,
        sort_state: @current_sort_state,
        merge_cells: @current_merge_cells.empty? ? nil : @current_merge_cells,
        conditional_formats: @current_conditional_formats.empty? ? nil : @current_conditional_formats,
        data_validations: @current_data_validations.empty? ? nil : @current_data_validations,
        hyperlinks: info[:enriched_hyperlinks].empty? ? nil : info[:enriched_hyperlinks],
        print_options: written_setting(Elements::PrintOptions, @current_print_options),
        page_margins: @current_page_margins,
        page_setup: written_setting(Elements::PageSetup, @current_page_setup),
        header_footer: written_setting(Elements::HeaderFooter, @current_header_footer),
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
      @held_sheets[DslHelpers.excel_name_key(@current_sheet)] = [@current_held_rows, @current_row_index]

      @current_sheet = nil
      @dynamic_formulas ||= @current_row_writer.dynamic_formulas?
      @current_row_writer = nil
      @sheet_entry_started = false
    end
  end
end
