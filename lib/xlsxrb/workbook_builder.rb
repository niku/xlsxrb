# frozen_string_literal: true

# rbs_inline: enabled

require_relative "worksheet_builder"

module Xlsxrb
  # DSL context for building an in-memory {Elements::Workbook} in {Xlsxrb.build}.
  #
  # @example Build an in-memory workbook with multiple sheets
  #   workbook = Xlsxrb.build do |builder|
  #     builder.sheet("Sales") do |sheet|
  #       sheet.row(["Product", "Revenue"])
  #       sheet.row(["Widget", 1000])
  #     end
  #     builder.core_properties(creator: "Reporting System")
  #   end
  #
  # @api public
  class WorkbookBuilder
    OMITTED = Object.new.freeze
    private_constant :OMITTED

    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel specifications.
    # @param default_font [String, Hash, Elements::Font, nil] Optional default font name, options Hash, or {Elements::Font}.
    #: (?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?) -> void
    def initialize(strict_excel_mode: true, default_font: nil)
      @strict_excel_mode = strict_excel_mode
      @default_font = default_font.is_a?(Elements::Font) ? default_font.to_h.compact : default_font
      @sheets = [] # Each sheet without its rows, for its name and state
      @sheet_snapshots = [] # Each sheet as its block left it, rows still pending
      @sheet_builders = [] # Keep track of sheet builders for style processing
      @style_log = StyleLog.new # When each style is defined, for the rows that use it
      @defined_names = []
      @styles = {}
      @named_cell_styles = []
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

    # Sets or configures the workbook-wide default font.
    #
    # @param name [String, Hash, nil] Font name or font options Hash.
    # @param size [Float, Integer, nil] Font size in points.
    # @param opts [Hash] Additional font options (e.g. `bold:`, `italic:`, `family:`, `charset:`, `color:`).
    # @return [void]
    # @api public
    #: (?String | Hash[Symbol, untyped]? name, ?Float | Integer | nil size, **untyped opts) -> void
    def default_font(name = nil, size = nil, **opts)
      existing = case @default_font
                 when Hash
                   @default_font.dup
                 when String
                   { name: @default_font }
                 else
                   {}
                 end
      if name.is_a?(Hash)
        opts = name.merge(opts)
        name = opts[:name]
      end
      validated = DslHelpers.validate_font_fill_enums!(DslHelpers.validate_allowed_keywords(opts, allowed: DslHelpers::DEFAULT_FONT_KEYS, context: "default_font"))
      existing[:name] = name if name
      existing[:size] = size if size
      @default_font = existing.merge(validated)
    end

    # @return [Hash{String => StyleBuilder}]
    # @api private
    attr_reader :styles #: Hash[String, StyleBuilder]

    # Defines or configures a named cell style at the workbook level.
    #
    # @example
    #   workbook.style(:header, bold: true, fill_color: "4F81BD", font_color: "FFFFFF")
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

    # Defines a workbook-level named cell style (<cellStyle> / <cellStyleXfs>) visible in
    # Excel's Cell Styles gallery. The style name can also be referenced in `cell_styles:`
    # on rows or columns.
    #
    # @example Define Heading 1 built-in cell style
    #   workbook.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 15, font_color: "1F4E79")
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
      style_name = name.to_s
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      @named_cell_styles << {
        name: style_name,
        builder: style_builder,
        builtin_id: builtin_id,
        i_level: i_level,
        hidden: hidden,
        custom_builtin: custom_builtin
      }
      @styles[style_name] = style_builder
      @style_log.record(style_name, style_builder)
      nil
    end

    # Creates an {Elements::Formula} object.
    #
    # @param expression [String] The formula expression without leading '='.
    # @param cached_value [Object, nil] Optional precomputed value.
    # @param type [Symbol, nil] Formula type (:shared, :array, etc.).
    # @param ref [String, nil] Target cell or range reference.
    # @param shared_index [Integer, nil] Shared formula group index (0-based).
    # @return [Elements::Formula]
    # @api public
    #: (String expression, ?cached_value: (String | Numeric | bool | Elements::CellError | nil), ?type: Symbol?, ?ref: String?, ?shared_index: Integer?) -> Elements::Formula
    def formula(...)
      Xlsxrb.formula(...)
    end

    # Creates an array or dynamic array {Elements::Formula} object.
    #
    # @param expression [String] The formula expression without leading '='.
    # @param ref [String, nil] Target cell or range reference (keyword).
    # @param cached_value [Object, nil] Optional precomputed value.
    # @return [Elements::Formula]
    # @api public
    #: (String expression, ?ref: String?, ?cached_value: (String | Numeric | bool | Elements::CellError | nil), **untyped attrs) -> Elements::Formula
    def array_formula(...)
      Xlsxrb.array_formula(...)
    end

    # Creates a shared formula {Elements::Formula} object.
    #
    # @param expression [String, nil] The formula expression.
    # @param shared_index [Integer, nil] Shared formula group index (0-based).
    # @param ref [String, nil] Target range for master cell.
    # @param cached_value [Object, nil] Optional precomputed value.
    # @return [Elements::Formula]
    # @api public
    #: (?String? expression, ?shared_index: Integer?, ?ref: String?, ?cached_value: (String | Numeric | bool | Elements::CellError | nil)) -> Elements::Formula
    def shared_formula(...)
      Xlsxrb.shared_formula(...)
    end

    # Creates an {Elements::RichText} object.
    #
    # @param runs [Array] Text runs or styling options.
    # @return [Elements::RichText]
    # @api public
    #: (*(Hash[Symbol, untyped] | Elements::RichTextRun | String | Array[untyped] | untyped) runs, ?text: String?, ?base_font: untyped, **untyped font_props) -> Elements::RichText
    def rich_text(...)
      Xlsxrb.rich_text(...)
    end

    # Creates or returns an {Elements::CellError} object.
    #
    # @param code [String, Symbol, Elements::CellError] Error code or symbol.
    # @return [Elements::CellError]
    # @api public
    #: (String | Symbol | Elements::CellError code) -> Elements::CellError
    def cell_error(...)
      Xlsxrb.cell_error(...)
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

    # Returns the ratio between the sheet tabs bar and the horizontal scroll bar (0-1000).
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

    # Gets the internal code name of the workbook.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      @workbook_properties[:code_name]
    end

    # Sets the internal code name of the workbook.
    #
    # @param name [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil name) -> String?
    def code_name=(name)
      @workbook_properties[:code_name] = name&.to_s
    end

    # Configures or queries workbook-level properties.
    #
    # When called with no arguments, returns the {Elements::WorkbookProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @note **SECURITY WARNING:** If you set `:update_links` to anything other than `:never`,
    #   you may expose end-users to malicious external reference vulnerabilities (e.g., CSV/DDE Injection)
    #   when they open the generated Excel file. Ensure you fully trust the exported data.
    #
    # @param opts [Hash] Workbook properties map.
    # @return [Elements::WorkbookProperties, void]
    # @api public
    #: () -> Elements::WorkbookProperties
    #: (**untyped opts) -> void
    def workbook_properties(**opts)
      return Elements::WorkbookProperties.new(**@workbook_properties) if opts.empty?

      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, opts)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      @workbook_properties.merge!(validated)
      nil
    end

    # Sets workbook-level properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @api public
    #: (untyped props) -> void
    def workbook_properties=(props)
      h = props.respond_to?(:to_h) ? props.to_h : (props || {})
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, h)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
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

    # Returns the list of worksheet names added to this workbook so far.
    #
    # @return [Array<String>] Worksheet names.
    # @api public
    #: () -> Array[String]
    def sheet_names
      (@sheets.map { |s| s.respond_to?(:name) ? s.name : s.to_s } + @sheet_builders.map(&:name)).uniq
    end

    # Adds a new worksheet to the workbook.
    #
    # @param name [String, nil] Sheet name (max 31 chars, no forbidden chars `[ ] * ? / \ :`).
    # @param state [Symbol, nil] Sheet visibility state (:visible, :hidden, :very_hidden).
    # @param tab_color [String, Hash, Symbol, nil] Tab color hex string (e.g. "FF0000") or hash options.
    # @param code_name [String, Symbol, nil] Internal VBA code name of the sheet.
    # @param opts [Hash] Additional sheet properties.
    # @yield [sheet_builder]
    # @yieldparam sheet_builder [Xlsxrb::WorksheetBuilder]
    # @return [DeferredWorksheet] The sheet as {WorksheetBuilder#build} returns it, with
    #   style names in its cells. It is built when first used.
    # @raise [ArgumentError] If sheet name violates Excel limits in strict mode.
    # @api public
    #: (?String? name, ?state: Symbol?, ?tab_color: String | Hash[Symbol, untyped] | Symbol | nil, ?code_name: String | Symbol | nil, **untyped opts) ?{ (WorksheetBuilder) -> void } -> DeferredWorksheet
    def sheet(name = nil, state: nil, tab_color: nil, code_name: nil, **opts)
      sheet_count = [@sheets.size, @sheet_builders.size].max
      name ||= "Sheet#{sheet_count + 1}"
      raise ArgumentError, "Sheet name '#{name}' must be <= 31 characters, counted in UTF-16 code units as Excel does (Excel limitation)" if @strict_excel_mode && Ooxml::Utils.utf16_length(name) > 31
      raise ArgumentError, "Sheet name '#{name}' contains invalid characters (Excel limitation)" if name.match?(Elements::Worksheet.forbidden_name_chars)
      raise ArgumentError, "Sheet name '#{name}' cannot start or end with an apostrophe (Excel limitation)" if @strict_excel_mode && (name.start_with?("'") || name.end_with?("'"))
      raise ArgumentError, "Sheet name '#{name}' is reserved by Excel (Excel limitation)" if @strict_excel_mode && name.casecmp?("History")

      existing_names = @sheets.map { |s| s.respond_to?(:name) ? s.name.downcase : s.to_s.downcase } + @sheet_builders.map { |sb| sb.name.downcase }
      raise ArgumentError, "Sheet name '#{name}' is already used. Excel requires unique sheet names." if @strict_excel_mode && existing_names.include?(name.downcase)

      active = opts.delete(:active)
      state = opts.delete(:state) if opts.key?(:state)
      hidden = opts.delete(:hidden)
      code_name = opts.delete(:code_name) if opts.key?(:code_name)
      tab_color = opts.delete(:tab_color) if opts.key?(:tab_color)
      state ||= :hidden if hidden
      state = Elements::Enums.normalize_input!(:sheet_state, state, name: :state) || :visible

      if active
        @active_sheet = name
        @workbook_view.delete(:active_sheet_index)
      end

      sheet_builder = WorksheetBuilder.new(name, strict_excel_mode: @strict_excel_mode, state: state, style_log: @style_log)
      sheet_builder.code_name = code_name if code_name
      sheet_builder.tab_color = tab_color if tab_color
      sheet_builder.sheet_properties(**opts) unless opts.empty?
      @sheet_builders << sheet_builder
      yield sheet_builder if block_given?
      @defined_names.concat(sheet_builder.defined_names)
      sheet_builder.defined_names.clear
      snapshot = sheet_builder.close
      @sheet_snapshots << snapshot
      @sheets << snapshot.frame
      DeferredWorksheet.new(snapshot)
    end

    # Adds a worksheet, as {#sheet} does.
    #
    # @deprecated Use {#sheet} to add a sheet. In version 0.3.0, this method will return the
    #   {WorksheetBuilder} of an existing sheet, or of the current sheet without an argument,
    #   and raise for a sheet that does not exist. Calling it with an argument, or without
    #   one after a sheet was added, warns.
    #
    # @param name_or_index [String, Symbol, Integer, nil]
    # @yield [sheet_builder]
    # @return [DeferredWorksheet]
    # @api public
    #: (?String | Symbol | Integer | nil name_or_index) ?{ (WorksheetBuilder) -> void } -> DeferredWorksheet
    def [](name_or_index = nil, &)
      if !name_or_index.nil?
        Deprecation.warn(INDEX_CREATES_SHEET_MESSAGE)
      elsif !@sheet_builders.empty?
        Deprecation.warn(INDEX_ADDS_SHEET_MESSAGE)
      end
      sheet(name_or_index&.to_s, &)
    end

    INDEX_CREATES_SHEET_MESSAGE = "Creating a sheet with WorkbookBuilder#[] is deprecated; use sheet. In version 0.3.0, " \
                                  "#[] will return the WorksheetBuilder of an existing sheet and raise for a sheet that does not exist."
    INDEX_ADDS_SHEET_MESSAGE = "WorkbookBuilder#[] without an argument adds a sheet; in version 0.3.0 it will return " \
                               "the current sheet instead. Use sheet to add a sheet."
    private_constant :INDEX_CREATES_SHEET_MESSAGE, :INDEX_ADDS_SHEET_MESSAGE

    # --- Workbook-Level Methods ---

    # Adds a defined name (named range or formula) to the workbook.
    # Bare cell references and coordinate keywords are automatically formatted with sheet quotes and absolute $ references.
    #
    # @param name [String] Defined name identifier.
    # @param value [Object, nil] Value or formula expression.
    # @param sheet [String, nil] Reference sheet name for coordinates/formula.
    # @param scope [String, Symbol, nil] Optional sheet name or :workbook for scope (defaults to workbook).
    # @param hidden [Boolean] Whether the defined name is hidden from Excel's UI.
    # @param columns [Integer, String, nil] Column index or letter for coordinate-based reference.
    # @param rows [Integer, Range, nil] Row or row range (0-based) for coordinate-based reference.
    # @param range [String, nil] Cell range reference.
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?sheet: String?, ?scope: (String | Symbol)?, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped) -> void
    def defined_name(name, value = nil, sheet: nil, scope: nil, hidden: false, columns: nil, rows: nil, range: nil)
      normalized_val = DslHelpers.normalize_defined_name_value(value, sheet: sheet, columns: columns, rows: rows, range: range)
      entry = { name: name, value: normalized_val, hidden: hidden }
      local_sheet = if scope
                      scope == :workbook ? nil : scope.to_s
                    end
      entry[:local_sheet_name] = local_sheet if local_sheet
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

    # Returns the print area range for the sheet, or nil if none.
    #
    # @param sheet [String, nil] Target sheet name (defaults to latest or "Sheet1").
    # @return [String, nil]
    # @api public
    #: (?sheet: String?) -> String?
    def print_area(sheet: nil)
      sheet_name = sheet || @sheets.last&.name || "Sheet1"
      dn = @defined_names.find { |d| d[:name] == "_xlnm.Print_Area" && d[:local_sheet_name] == sheet_name }
      dn ? dn[:value].split("!", 2).last.tr("$", "") : nil
    end

    # Sets the print area for the current worksheet.
    #
    # @param range [String, nil] Cell range (e.g. "A1:G50").
    # @return [String, nil]
    # @api public
    #: (String? range) -> String?
    def print_area=(range)
      sheet_name = @sheets.last&.name || "Sheet1"
      set_print_area(range, sheet: sheet_name)
    end

    # Sets or gets repeating print titles (rows and/or columns) for pagination.
    #
    # When called with no row/column arguments, returns the {Elements::PrintTitles} value object or nil.
    # When called with row/column arguments, sets repeating print titles and returns nil.
    #
    # @param rows [String, nil] Repeating row range (e.g. "1:2").
    # @param columns [String, nil] Repeating column range (e.g. "A:B").
    # @param sheet [String, nil] Target sheet name.
    # @return [Elements::PrintTitles, nil, void]
    # @api public
    #: () -> Elements::PrintTitles?
    #: (?rows: (String | Integer | Range[Integer])?, ?columns: (String | Integer | Symbol | Range[untyped])?, ?sheet: String?) -> void
    def print_titles(rows: nil, columns: nil, sheet: nil)
      sheet_name = sheet || @sheets.last&.name || "Sheet1"
      if rows.nil? && columns.nil?
        existing = @defined_names.find { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet_name }
        return nil unless existing

        c = Regexp.last_match(1).delete("$") if existing[:value] =~ /'(?:''|[^'])*'!\$([A-Za-z]+:\$[A-Za-z]+)/
        r = Regexp.last_match(1).delete("$") if existing[:value] =~ /'(?:''|[^'])*'!\$([0-9]+:\$[0-9]+)/
        return Elements::PrintTitles.new(rows: r, columns: c)
      end

      c = DslHelpers.normalize_print_titles_columns(columns)
      r = DslHelpers.normalize_print_titles_rows(rows)
      existing = @defined_names.find { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet_name }
      if existing && (r.nil? || c.nil?)
        c = Regexp.last_match(1).delete("$") if c.nil? && existing[:value] =~ /'(?:''|[^'])*'!\$([A-Za-z]+:\$[A-Za-z]+)/
        r = Regexp.last_match(1).delete("$") if r.nil? && existing[:value] =~ /'(?:''|[^'])*'!\$([0-9]+:\$[0-9]+)/
      end
      quoted_sheet = DslHelpers.quote_sheet_name(sheet_name)
      parts = []
      parts << "#{quoted_sheet}!$#{c.sub(":", ":$")}" if c
      parts << "#{quoted_sheet}!$#{r.sub(":", ":$")}" if r
      value = parts.join(",")
      @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet_name }
      defined_name("_xlnm.Print_Titles", value, sheet: sheet_name, scope: sheet_name)
      nil
    end

    # Sets repeating print titles.
    #
    # @param opts [Elements::PrintTitles, Hash, nil] Options with :rows and/or :columns.
    # @return [Elements::PrintTitles, Hash, nil]
    # @api public
    #: (Elements::PrintTitles | Hash[Symbol, untyped] | nil opts) -> (Elements::PrintTitles | Hash[Symbol, untyped] | nil)
    def print_titles=(opts)
      if opts.nil?
        sheet_name = @sheets.last&.name || "Sheet1"
        @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sheet_name }
      else
        h = opts.respond_to?(:to_h) ? opts.to_h : opts
        print_titles(**h)
      end
      opts
    end

    # Sets repeating title rows for pagination on the target or active sheet.
    #
    # @example Repeat first row
    #   wb.repeat_rows(0)
    #
    # @param first [Integer, String] First row index (0-based) or range string (e.g. "1:2").
    # @param last [Integer, String, nil] Optional last row index (0-based).
    # @param sheet [String, nil] Target sheet name.
    # @return [void]
    # @api public
    #: (Integer | String first, ?(Integer | String)? last, ?sheet: String?) -> void
    def repeat_rows(first, last = nil, sheet: nil)
      rows_str = if first.is_a?(String)
                   first.include?(":") ? first : "#{first}:#{last || first}"
                 else
                   last ||= first
                   "#{first + 1}:#{last + 1}"
                 end
      print_titles(rows: rows_str, sheet: sheet)
    end

    # Sets repeating title columns for pagination on the target or active sheet.
    #
    # @example Repeat columns A through C
    #   wb.repeat_columns("A", "C")
    #
    # @param first [Integer, String] First column index (0-based) or column name/range.
    # @param last [Integer, String, nil] Optional last column index/name.
    # @param sheet [String, nil] Target sheet name.
    # @return [void]
    # @api public
    #: (Integer | String first, ?(Integer | String)? last, ?sheet: String?) -> void
    def repeat_columns(first, last = nil, sheet: nil)
      cols_str = if first.is_a?(String)
                   first.include?(":") ? first : "#{first}:#{last || first}"
                 else
                   first_name = Elements::Cell._column_letter(first)
                   last_name = if last.is_a?(Integer)
                                 Elements::Cell._column_letter(last)
                               elsif last
                                 last.to_s
                               else
                                 first_name
                               end
                   "#{first_name}:#{last_name}"
                 end
      print_titles(columns: cols_str, sheet: sheet)
    end

    # Sets or returns workbook structure and window protection.
    #
    # @param opts [Hash] Protection options (e.g. lock_structure: true, password: "secret").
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

    # Configures or queries Dublin Core document metadata properties.
    #
    # When called with no arguments, returns the {Elements::CoreProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @param opts [Hash] Core properties map (:creator, :title, :subject, :description, etc.).
    # @return [Elements::CoreProperties, void]
    # @api public
    #: () -> Elements::CoreProperties
    #: (**untyped opts) -> void
    def core_properties(**opts)
      return Elements::CoreProperties.new(**@core_properties) if opts.empty?

      @core_properties.merge!(DslHelpers.validate_strict_keywords(Elements::CoreProperties, opts))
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
      @core_properties = DslHelpers.validate_strict_keywords(Elements::CoreProperties, h)
      nil
    end

    # Configures or queries extended application metadata properties.
    #
    # When called with no arguments, returns the {Elements::AppProperties} value object.
    # When called with keyword options, configures properties and returns nil.
    #
    # @param opts [Hash] Application properties map (:company, :manager, :app_version, etc.).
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

    # Sets multiple core, app, and/or custom properties simultaneously.
    #
    # @param core [Hash{Symbol => Object}, nil] Core properties map.
    # @param app [Hash{Symbol => Object}, nil] App properties map.
    # @param custom [Hash{String, Symbol => Object}, nil] Custom properties map.
    # @return [void]
    # @api public
    #: (?core: Hash[Symbol, String | Integer | Time]?, ?app: Hash[Symbol, String | Integer | Time]?, ?custom: Hash[String | Symbol, untyped]?) -> void
    def properties(core: nil, app: nil, custom: nil)
      core_properties(**core) if core
      app_properties(**app) if app
      custom&.each { |k, v| custom_property(k.to_s, v) }
    end

    # Adds a custom document property.
    #
    # @param name [String] Property name.
    # @param value [String, Integer, Float, Boolean, Time] Property value.
    # @param type [Symbol] Value type (:string, :number, :bool, :date).
    # @param link_target [String, nil] Optional bookmark or named-range link target.
    # @return [void]
    # @api public
    #: (String name, String | Integer | Float | bool | Time value, ?type: ::Symbol, ?link_target: String?) -> void
    def custom_property(name, value, type: :string, link_target: nil)
      entry = { name: name, value: value, type: type }
      entry[:link_target] = link_target if link_target
      @custom_properties << entry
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
                   type: cp[:type] || cp["type"] || :string,
                   link_target: cp[:link_target] || cp["link_target"]
                 )
               end
        [prop.name.to_s, prop]
      end.freeze
    end

    # Builds and returns the compiled {Elements::Workbook}.
    #
    # @deprecated Use {Xlsxrb.build} instead. Becomes private in 0.3.0.
    # @return [Elements::Workbook]
    # @raise [ArgumentError] If workbook contains zero sheets in strict mode.
    # @api public
    #: () -> Elements::Workbook
    def build
      Deprecation.warn("WorkbookBuilder#build is deprecated and will become private in 0.3.0; use Xlsxrb.build instead.")
      build_workbook
    end

    private

    #: () -> Elements::Workbook
    def build_workbook
      if @strict_excel_mode
        raise ArgumentError, "Workbook must contain at least one sheet (Excel limitation)" if @sheets.empty?
        raise ArgumentError, "Workbook must contain at least one visible sheet (Excel limitation)" if @sheets.none? { |s| s.state == :visible }
      end

      # Process styles from all sheets and collect style definitions
      processed_sheets, styles_definition = process_styles(@sheet_snapshots)

      # Auto-register print_area and print_titles defined names from sheet builders if not explicitly defined
      @sheet_builders.each do |sb|
        set_print_area(sb.print_area, sheet: sb.name) if sb.print_area && @defined_names.none? { |dn| dn[:name] == "_xlnm.Print_Area" && dn[:local_sheet_name] == sb.name }
        print_titles(rows: sb.print_titles.rows, columns: sb.print_titles.columns, sheet: sb.name) if sb.print_titles && @defined_names.none? { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sb.name }
        sb.defined_names&.each do |dn|
          @defined_names << dn
        end
      end

      active_tab_idx = if @active_sheet.is_a?(Integer)
                         @active_sheet
                       elsif @active_sheet
                         idx = processed_sheets.find_index { |s| s.name == @active_sheet.to_s }
                         raise ArgumentError, "Active sheet '#{@active_sheet}' not found" if idx.nil? && @strict_excel_mode

                         idx
                       end

      if active_tab_idx.nil?
        first_vis_idx = processed_sheets.find_index { |s| s.state == :visible }
        active_tab_idx = first_vis_idx if first_vis_idx&.positive?
      end

      if active_tab_idx.is_a?(Integer) && @strict_excel_mode
        target = processed_sheets[active_tab_idx]
        raise ArgumentError, "Active sheet index #{active_tab_idx} out of bounds" if target.nil?
        raise ArgumentError, "Cannot set hidden sheet '#{target.name}' as active sheet" if target.state != :visible
      end

      first_sheet_idx = if @first_sheet.is_a?(Integer)
                          @first_sheet
                        elsif @first_sheet
                          idx = processed_sheets.find_index { |s| s.name == @first_sheet.to_s }
                          raise ArgumentError, "First sheet '#{@first_sheet}' not found" if idx.nil? && @strict_excel_mode

                          idx
                        end

      wb_view = @workbook_view.dup
      wb_view[:active_sheet_index] = active_tab_idx unless active_tab_idx.nil?
      wb_view[:first_sheet_index] = first_sheet_idx unless first_sheet_idx.nil?

      # Store workbook-level metadata in unmapped_data
      wb_meta = {}
      dns = resolve_defined_names(@defined_names, processed_sheets)
      wb_meta[:defined_names] = dns unless dns.empty?
      wb_meta[:core_properties] = @core_properties unless @core_properties.empty?
      wb_meta[:app_properties] = @app_properties unless @app_properties.empty?
      wb_meta[:custom_properties] = @custom_properties unless @custom_properties.empty?
      wb_meta[:workbook_protection] = @workbook_protection if @workbook_protection
      wb_meta[:workbook_properties] = @workbook_properties unless @workbook_properties.empty?
      wb_meta[:workbook_view] = wb_view unless wb_view.empty?
      wb_meta[:calc_properties] = @calc_properties unless @calc_properties.empty?

      Elements::Workbook.new(
        sheets: processed_sheets,
        styles: styles_definition,
        unmapped_data: wb_meta.empty? ? {} : { facade: wb_meta },
        defined_names: dns,
        workbook_properties: @workbook_properties,
        workbook_view: wb_view,
        calc_properties: @calc_properties
      )
    end

    #: (String? range, ?sheet: String?) -> String?
    def set_print_area(range, sheet: nil)
      sheet_name = sheet || @sheets.last&.name || "Sheet1"
      @defined_names.reject! { |dn| dn[:name] == "_xlnm.Print_Area" && dn[:local_sheet_name] == sheet_name }
      if range
        value = "#{DslHelpers.quote_sheet_name(sheet_name)}!#{absolute_range(range)}"
        defined_name("_xlnm.Print_Area", value, sheet: sheet_name, scope: sheet_name)
      end
      range&.to_s
    end

    #: (untyped range) -> untyped
    def absolute_range(range)
      DslHelpers.absolute_range(range)
    end

    #: (untyped names, untyped sheets) -> untyped
    def resolve_defined_names(names, sheets)
      sheet_names = sheets.map(&:name)
      names.map do |dn|
        resolved = dn.dup
        if dn[:local_sheet_name]
          idx = sheet_names.index(dn[:local_sheet_name])
          resolved[:local_sheet_id] = idx if idx
          resolved.delete(:local_sheet_name)
        end
        resolved
      end
    end

    # Registers the styles of every sheet and builds the sheets' rows with their style
    # names resolved to style indexes. Each cell is created once, here.
    #: (Array[WorksheetBuilder::Snapshot] sheets) -> [Array[Elements::Worksheet], Hash[Symbol, untyped]]
    def process_styles(sheets)
      # Collect all unique StyleBuilders from workbook and sheets
      all_style_builders = @styles.dup
      @sheet_builders.each do |sheet_builder|
        sheet_builder.styles.each do |style_name, style_builder|
          all_style_builders[style_name.to_s] = style_builder
        end
      end

      # Also collect inline styles from columns and rows
      sheets.each do |sheet|
        sheet.frame.columns.each do |col|
          raw_col_style = col.style_index
          next unless raw_col_style.is_a?(Hash)

          inline_name = "__inline_col_#{raw_col_style.hash}"
          next if all_style_builders.key?(inline_name)

          sb = StyleBuilder.new(inline_name)
          sb.__send__(:apply_options_internal!, **raw_col_style)
          all_style_builders[inline_name] = sb
        end

        sheet.rows.each do |row|
          raw_row_style = row.style
          next unless raw_row_style.is_a?(Hash)

          inline_name = "__inline_row_#{raw_row_style.hash}"
          next if all_style_builders.key?(inline_name)

          sb = StyleBuilder.new(inline_name)
          sb.__send__(:apply_options_internal!, **raw_row_style)
          all_style_builders[inline_name] = sb
        end
      end

      # A name defined more than once with different formats stands for the definition
      # made last before each row was added, or for the first one if the row came before
      # all of them, as for rows written by StreamWriter. The definition the name holds
      # in all_style_builders keeps the name; each other one gets a key of its own, and
      # is registered after the other styles if a row, a column, or a cell uses it.
      versions = {} #: Hash[String, Array[[Integer, String]]]
      version_builders = {} #: Hash[String, StyleBuilder]
      @style_log.definitions.each do |name, definitions|
        current = all_style_builders[name]
        next if current.nil? || definitions.all? { |(_, builder)| builder.equal?(current) || builder.same_format?(current) }

        versions[name] = definitions.map do |defined_at, builder|
          next [defined_at, name] if builder.equal?(current)

          key = "#{name}\u0000#{defined_at}"
          version_builders[key] = builder
          [defined_at, key]
        end
      end
      used_versions = {} #: Hash[String, true]

      # One pass over the cells checks their style names (names that were never defined
      # are a mistake, not an unstyled cell) and finds the Date and Time cells styled
      # without a number format. Those get a variant of their style that keeps the
      # default date or time format. The variants are registered after every other
      # style, in the order they are found.
      date_variants = {}
      variant_builders = {}
      checked_style = style_key = nil
      sheets.each do |sheet|
        sheet.frame.columns.each do |col|
          DslHelpers.check_style_name!(col.style_index, all_style_builders)
          use_style_version(col.style_index, sheet.column_style_clocks[col.index], versions, used_versions) unless versions.empty?
        end
        sheet.rows.each do |row|
          DslHelpers.check_style_name!(row.style, all_style_builders)
          use_style_version(row.style, row.clock, versions, used_versions) unless versions.empty?
          styles = row.styles
          next if styles.nil?

          values = row.values
          if styles.is_a?(Array)
            col_index = 0
            while col_index < styles.size
              style = styles[col_index]
              unless style.nil?
                # Rows usually repeat one style object; check it once.
                unless style.equal?(checked_style)
                  # Symbol#name looks a Symbol up without allocating a String.
                  style_key = style.is_a?(Symbol) ? style.name : style
                  DslHelpers.check_style_name!(style, all_style_builders) unless all_style_builders.key?(style_key)
                  checked_style = style
                end
                use_style_version(style_key, row.clock, versions, used_versions) unless versions.empty?
                add_date_variant(values[col_index], style_key, row.clock, versions, all_style_builders, version_builders, date_variants, variant_builders) if style_key.is_a?(String)
              end
              col_index += 1
            end
          elsif row.width.positive?
            unless styles.equal?(checked_style)
              style_key = styles.is_a?(Symbol) ? styles.name : styles
              DslHelpers.check_style_name!(styles, all_style_builders) unless all_style_builders.key?(style_key)
              checked_style = styles
            end
            use_style_version(style_key, row.clock, versions, used_versions) unless versions.empty?
            values.each { |value| add_date_variant(value, style_key, row.clock, versions, all_style_builders, version_builders, date_variants, variant_builders) } if style_key.is_a?(String)
          end
        end
      end
      version_builders.each { |key, builder| all_style_builders[key] ||= builder if used_versions.key?(key) }
      variant_builders.each { |name, builder| all_style_builders[name] ||= builder }

      if all_style_builders.empty? && @named_cell_styles.empty?
        named_sheets = sheets.map(&:worksheet)
        if @default_font
          temp_writer = Ooxml::Writer.new(default_font: @default_font)
          return [named_sheets, extract_styles_from_writer(temp_writer)]
        end
        return [named_sheets, {}]
      end

      # Create a temporary writer to register styles and get numeric IDs
      temp_writer = Ooxml::Writer.new(default_font: @default_font)
      style_name_to_id = {}
      named_builders = {}
      @named_cell_styles.each do |entry|
        _, style_id = StyleBuilder.register_named_cell_style(
          entry[:builder], temp_writer,
          name: entry[:name],
          builtin_id: entry[:builtin_id],
          i_level: entry[:i_level],
          hidden: entry[:hidden],
          custom_builtin: entry[:custom_builtin]
        )
        style_name_to_id[entry[:name]] = style_id
        named_builders[entry[:name]] = entry[:builder]
      end
      all_style_builders.each do |name, builder|
        next if named_builders[name.to_s].equal?(builder)

        style_id = builder.register_with(temp_writer)
        style_name_to_id[name.to_s] = style_id
      end

      # Capture the style definitions from the temporary writer
      styles_definition = extract_styles_from_writer(temp_writer)

      # Build all sheets with resolved style IDs and style inheritance
      updated_sheets = sheets.map do |sheet|
        col_style_map = {}
        col_fmt_map = {}

        new_columns = sheet.frame.columns.map do |col|
          raw_col_style = col.style_index
          resolved_col_style = if raw_col_style.is_a?(Hash)
                                 inline_name = "__inline_col_#{raw_col_style.hash}"
                                 sb = all_style_builders[inline_name]
                                 if sb&.number_format
                                   col_fmt_map[col.index] = sb.number_format.is_a?(String) ? sb.number_format : Ooxml::Utils::BUILTIN_NUM_FMT_CODES[sb.number_format]
                                 end
                                 style_name_to_id[inline_name]
                               elsif (raw_col_style.is_a?(String) || raw_col_style.is_a?(Symbol)) && style_name_to_id.key?(raw_col_style.to_s)
                                 col_key = style_version(raw_col_style.to_s, sheet.column_style_clocks[col.index], versions)
                                 sb = all_style_builders[col_key]
                                 if sb&.number_format
                                   col_fmt_map[col.index] = sb.number_format.is_a?(String) ? sb.number_format : Ooxml::Utils::BUILTIN_NUM_FMT_CODES[sb.number_format]
                                 end
                                 style_name_to_id[col_key]
                               else
                                 raw_col_style
                               end

          col_style_map[col.index] = resolved_col_style if resolved_col_style
          if resolved_col_style == col.style_index
            col
          else
            unmapped = (col.unmapped_data || {}).dup
            unmapped[:style_name] = raw_col_style
            Elements::Column.new(
              index: col.index,
              width: col.width,
              hidden: col.hidden?,
              custom_width: col.custom_width?,
              best_fit: col.best_fit?,
              collapsed: col.collapsed?,
              outline_level: col.outline_level,
              style_index: resolved_col_style,
              end_index: col.end_index,
              unmapped_data: unmapped,
              errors: col.errors
            )
          end
        end

        last_raw_style = last_resolved_style = nil
        new_rows = sheet.rows.map do |row|
          row_clock = row.clock
          # A name may stand for another definition in this row, so resolve it again.
          last_raw_style = nil unless versions.empty?
          raw_row_style = row.style
          resolved_row_style = if raw_row_style.is_a?(Hash)
                                 inline_name = "__inline_row_#{raw_row_style.hash}"
                                 style_name_to_id[inline_name]
                               elsif (raw_row_style.is_a?(String) || raw_row_style.is_a?(Symbol)) && style_name_to_id.key?(raw_row_style.to_s)
                                 style_name_to_id[style_version(raw_row_style.to_s, row_clock, versions)]
                               elsif raw_row_style.is_a?(Integer)
                                 raw_row_style
                               end

          row_index = row.index
          values = row.values
          styles = row.styles
          codes = row.format_codes
          style_lookup = styles.is_a?(Array)
          code_lookup = codes.is_a?(Array)
          all_valid = row.within_limits?
          width = row.width
          cells = [] #: Array[Elements::Cell]
          col_index = 0
          while col_index < width
            value = col_index < values.size ? values[col_index] : nil
            style = style_lookup ? styles[col_index] : styles
            if value.nil? && style.nil?
              col_index += 1
              next
            end

            format_code = code_lookup ? codes[col_index] : codes
            raw_cell_style = style
            date_format = nil
            unless date_variants.empty?
              cell_value = value.is_a?(Elements::Formula) ? value.cached_value : value
              if (cell_value.is_a?(Date) || cell_value.is_a?(Time)) && (style.is_a?(String) || style.is_a?(Symbol))
                date_variant = date_variants[[style_version(style.to_s, row_clock, versions), cell_value.is_a?(Time) || cell_value.is_a?(DateTime)]]
                raw_cell_style, date_format = date_variant if date_variant
              end
            end

            resolved_cell_style = if raw_cell_style.nil?
                                    resolved_row_style || col_style_map[col_index]
                                  elsif raw_cell_style.equal?(last_raw_style)
                                    # Rows usually repeat one style object; reuse its last resolution.
                                    last_resolved_style
                                  else
                                    last_raw_style = raw_cell_style
                                    # Symbol#name looks a Symbol up without allocating a String.
                                    style_key = raw_cell_style.is_a?(Symbol) ? raw_cell_style.name : raw_cell_style
                                    style_key = style_version(style_key, row_clock, versions) if style_key.is_a?(String) && !versions.empty?
                                    last_resolved_style = (style_key.is_a?(String) && style_name_to_id[style_key]) || raw_cell_style
                                  end

            target_fmt = format_code || date_format || col_fmt_map[col_index]
            unchanged = resolved_cell_style == style && target_fmt == format_code
            valid = all_valid || Elements::Cell.valid_coordinates?(row_index, col_index)

            cells << if valid && !value.is_a?(Elements::Formula) && !(unchanged && style.is_a?(Integer))
                       # A valid cell has no errors, so it skips the checks of Cell.new.
                       Elements::Cell.fast_create(row_index, col_index, value, resolved_cell_style, nil, value&.to_s, target_fmt)
                     elsif unchanged
                       WorksheetBuilder::PendingRow.cell(row_index, col_index, value, style, format_code, valid)
                     else
                       resolved_cell(row_index, col_index, value, resolved_cell_style, target_fmt, valid)
                     end
            col_index += 1
          end

          row.to_row(sheet.attach_links(cells), resolved_row_style)
        end

        sheet.worksheet(new_rows, new_columns)
      end

      [updated_sheets, styles_definition]
    end

    # Returns the key of the definition that the style +name+ stands for at style log
    # +clock+: the last one made by then, or the first one if none was. A name defined
    # once, or always with the same format, is its own key.
    #: (String name, Integer? clock, Hash[String, Array[[Integer, String]]] versions) -> String
    def style_version(name, clock, versions)
      definitions = versions[name]
      return name if definitions.nil? || clock.nil?

      key = definitions.first.last
      definitions.each do |defined_at, version_key|
        break if defined_at > clock

        key = version_key
      end
      key
    end

    # Marks the definition that the style +name+ stands for at style log +clock+ as used.
    #: (untyped name, Integer? clock, Hash[String, Array[[Integer, String]]] versions, Hash[String, true] used_versions) -> void
    def use_style_version(name, clock, versions, used_versions)
      name = name.name if name.is_a?(Symbol)
      return unless name.is_a?(String) && versions.key?(name)

      used_versions[style_version(name, clock, versions)] = true
    end

    # Records the date or time variant of the style named +style_key+ that a Date or
    # Time +value+ in a row added at style log +clock+ needs, if any.
    #: (untyped value, String style_key, Integer clock, Hash[String, Array[[Integer, String]]] versions, Hash[String, untyped] all_style_builders, Hash[String, StyleBuilder] version_builders, Hash[untyped, untyped] date_variants, Hash[String, untyped] variant_builders) -> void
    def add_date_variant(value, style_key, clock, versions, all_style_builders, version_builders, date_variants, variant_builders)
      value = value.cached_value if value.is_a?(Elements::Formula)
      return unless value.is_a?(Date) || value.is_a?(Time)

      style_key = style_version(style_key, clock, versions)
      style_builder = all_style_builders[style_key] || version_builders[style_key]
      variant = DslHelpers.date_style_variant(value, style_key, style_builder)
      return unless variant

      variant_name, number_format = variant
      date_variants[[style_key, value.is_a?(Time) || value.is_a?(DateTime)]] = variant
      variant_builders[variant_name] ||= style_builder.with_number_format(variant_name, number_format)
    end

    # Creates a cell whose style was resolved to +style+ (an index, or a name with no index).
    #: (Integer row_index, Integer column_index, untyped value, untyped style, String? format_code, bool valid_coordinates) -> Elements::Cell
    def resolved_cell(row_index, column_index, value, style, format_code, valid_coordinates)
      formula = nil
      if value.is_a?(Elements::Formula)
        formula = value
        value = formula.cached_value
        valid_coordinates &&= Elements::Cell.valid_value?(value)
      end
      raw_value = value&.to_s
      return Elements::Cell.fast_create(row_index, column_index, value, style, formula, raw_value, format_code) if valid_coordinates

      Elements::Cell.new(
        row_index: row_index,
        column_index: column_index,
        value: value,
        formula: formula,
        style: (style unless style.is_a?(Integer)),
        style_index: (style if style.is_a?(Integer)),
        raw_value: raw_value,
        format_code: format_code
      )
    end

    #: (untyped writer) -> Hash[Symbol, untyped]
    def extract_styles_from_writer(writer)
      # Extract style definitions from the writer that can be reused
      # This captures the fonts, fills, borders, xf entries, and named cell styles
      result = {
        fonts: writer.fonts.dup,
        fills: writer.fills.dup,
        borders: writer.borders.dup,
        cell_xfs: writer.xf_entries.dup,
        xf_entries: writer.xf_entries.dup,
        num_fmts: writer.num_fmts.dup
      }
      if @named_cell_styles.any?
        result[:cell_style_xfs] = writer.cell_style_xfs.dup
        result[:cell_styles] = writer.cell_style_names.dup
      end
      result
    end
  end
end
