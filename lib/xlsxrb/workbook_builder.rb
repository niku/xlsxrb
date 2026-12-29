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
  # The builder is open while the block given to {Xlsxrb.build} runs. Once the block has ended, every
  # method that configures the workbook or adds to it raises {Xlsxrb::Error}; the methods that
  # only report its state, such as {#sheet_names} and the getters called without arguments, still work.
  #
  # @api public
  class WorkbookBuilder
    OMITTED = Object.new.freeze
    private_constant :OMITTED

    # @param strict_excel_mode [Boolean] Whether to enforce Microsoft Excel specifications.
    # @param default_font [String, Hash, Elements::Font, nil] Optional default font name, options Hash, or {Elements::Font}.
    #: (?strict_excel_mode: bool, ?default_font: (String | Hash[Symbol, untyped] | Elements::Font)?) -> void
    def initialize(strict_excel_mode: true, default_font: nil)
      DslHelpers.warn_flag("strict_excel_mode", strict_excel_mode)
      @strict_excel_mode = strict_excel_mode
      @default_font = DslHelpers.given_default_font(default_font)
      ExcelInput.check_default_font(@default_font) if strict_excel_mode
      @sheet_builders = [] # The builder of each sheet, in sheet order
      @closed = false
      @style_log = StyleLog.new # When each style is defined, for the rows that use it
      @defined_names = []
      @defined_name_keys = {} #: Hash[[String, String?], bool]
      @sheet_name_keys = {} #: Hash[String, bool]
      @seen_table_names = {}
      @seen_table_display_names = {}
      @styles = {}
      @named_cell_styles = []
      @settings = DslHelpers::Settings.new # The settings given so far
      @core_properties = {}
      @app_properties = {}
      @custom_properties = {} #: Hash[String, Elements::CustomProperty]
      @custom_property_names = {} #: Hash[String, String]
      @workbook_protection = nil
      @workbook_properties = { update_links: :never }
      @workbook_view = {}
      @calc_properties = {}
      @active_sheet = nil
      @first_sheet = nil
    end

    # Sets or configures the workbook-wide default font.
    #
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
      existing = case @default_font
                 when Hash
                   @default_font.dup
                 when String
                   { name: @default_font }
                 else
                   {}
                 end
      name = name.to_h if name.is_a?(Elements::Font)
      if name.is_a?(Hash)
        opts = name.merge(opts)
        name = opts[:name]
      end
      validated = DslHelpers.default_font_options(opts, name: name, size: size)
      existing = existing.except(:family, :charset, :scheme) unless [nil, existing[:name]].include?(name || validated[:name])
      ExcelInput.check_font_name(name || opts[:name]) if @strict_excel_mode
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

    # Defines a workbook-level named cell style (<cellStyle> / <cellStyleXfs>) visible in
    # Excel's Cell Styles gallery. The style name can also be referenced in `cell_styles:`
    # on rows or columns.
    #
    # @example Define Heading 1 built-in cell style
    #   workbook.cell_style("Heading 1", builtin_id: 16, bold: true, font_size: 15, font_color: "1F4E79")
    #
    # @param name [String, Symbol] Display name of the cell style.
    # @param builtin_id [Integer, nil] Optional Excel built-in style ID (e.g. 16 for Heading 1).
    # @param outline_level [Integer, nil] Optional outline level for built-in heading/outline styles.
    # @param i_level [Integer, nil] Deprecated name of +outline_level+; rejected in version 0.4.0.
    # @param hidden [Boolean, nil] Whether to hide the style from Excel's style gallery UI.
    # @param custom_builtin [Boolean, nil] Whether this overrides a built-in style definition.
    # @param opts [Hash] Style options accepted by {StyleBuilder}.
    # @yield [style_builder]
    # @yieldparam style_builder [Xlsxrb::StyleBuilder]
    # @return [void]
    # @api public
    # @raise [ArgumentError] If both +outline_level+ and +i_level+ are given.
    #: (String | Symbol name, ?builtin_id: Integer?, ?outline_level: Integer?, ?i_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?, **untyped opts) ?{ (StyleBuilder) -> void } -> void
    def cell_style(name, builtin_id: nil, outline_level: nil, i_level: nil, hidden: nil, custom_builtin: nil, **opts)
      check_open!
      i_level = DslHelpers.rename_keywords({ outline_level: outline_level, i_level: i_level }.compact, DslHelpers::CELL_STYLE_KEYWORDS, "cell_style")[:i_level]
      DslHelpers.check_option_types(:cell_style, { builtin_id: builtin_id, i_level: i_level, hidden: hidden, custom_builtin: custom_builtin })
      style_name = DslHelpers.given_name("the name of a style", name)
      style_builder = StyleBuilder.new(style_name)
      style_builder.__send__(:apply_options_internal!, **opts) unless opts.empty?
      yield style_builder if block_given?
      ExcelInput.check_style(style_builder) if @strict_excel_mode
      DslHelpers.warn_replaced_style(style_name, @style_log.last(style_name), style_builder)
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
      DslHelpers.warn_attribute_value(Elements::WorkbookView, :show_sheet_tabs, visible)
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
      check_open!
      ExcelInput.check_tab_ratio(ratio) if @strict_excel_mode
      DslHelpers.warn_attribute_value(Elements::WorkbookView, :tab_ratio, ratio) unless ratio.is_a?(Integer) && ratio.positive?
      @workbook_view[:tab_ratio] = ratio
      ratio
    end

    # Gets the internal code name of the workbook.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def code_name
      Elements.frozen_value(@workbook_properties[:code_name])
    end

    # Sets the internal code name of the workbook.
    #
    # @param name [String, Symbol, nil] The code name.
    # @return [String, nil]
    # @api public
    #: (String | Symbol | nil name) -> String?
    def code_name=(name)
      check_open!
      ExcelInput.check_length("The code_name of a workbook", :code_name, name) if @strict_excel_mode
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

      check_open!
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, opts)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
      @workbook_properties.merge!(validated)
      @settings.called(:workbook_properties)
      nil
    end

    # Sets workbook-level properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @api public
    #: (untyped props) -> void
    def workbook_properties=(props)
      check_open!
      h = DslHelpers.given_options("workbook_properties=", props)
      validated = DslHelpers.validate_strict_keywords(Elements::WorkbookProperties, h)
      Elements::Enums.normalize_input!(:update_links, validated[:update_links], name: :update_links) if validated.key?(:update_links)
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
      @workbook_view.merge!(validated)
      @active_sheet = validated[:active_sheet_index] if validated.key?(:active_sheet_index)
      @first_sheet = validated[:first_sheet_index] if validated.key?(:first_sheet_index)
      @settings.called(:workbook_view)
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
      return Elements::CalculationProperties.new(**@calc_properties) if opts.empty?

      check_open!
      @calc_properties.merge!(DslHelpers.validate_renamed_keywords(Elements::CalculationProperties, opts, "calculation_properties"))
      @settings.called(:calculation_properties)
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
      @calc_properties = DslHelpers.validate_renamed_keywords(Elements::CalculationProperties, props, "calculation_properties=")
      @settings.assigned(:calculation_properties, props)
      nil
    end

    # Configures or queries workbook calculation properties (<calcPr>).
    #
    # @param opts [Hash] Workbook calculation properties map.
    # @return [Elements::CalculationProperties, void]
    # @deprecated Removed in 0.4.0. Use {#calculation_properties}.
    # @api public
    #: () -> Elements::CalculationProperties
    #: (**untyped opts) -> void
    def calc_properties(**opts)
      Deprecation.warn("WorkbookBuilder#calc_properties is deprecated and will be removed in 0.4.0; use calculation_properties.")
      calculation_properties(**opts)
    end

    # Sets workbook calculation properties.
    #
    # @param props [Hash, Elements::MetadataRecord]
    # @return [void]
    # @deprecated Removed in 0.4.0. Use {#calculation_properties=}.
    # @api public
    #: (untyped props) -> void
    def calc_properties=(props)
      Deprecation.warn("WorkbookBuilder#calc_properties= is deprecated and will be removed in 0.4.0; use calculation_properties=.")
      self.calculation_properties = props
      nil
    end

    # Returns the list of worksheet names added to this workbook so far.
    #
    # @return [Array<String>] Worksheet names.
    # @api public
    #: () -> Array[String]
    def sheet_names
      @sheet_builders.map(&:name).freeze
    end

    # Adds a new worksheet to the workbook and makes it the current sheet.
    #
    # The sheet can be written through the yielded or returned {WorksheetBuilder}, or
    # through the one that {#[]} returns, until the block given to {Xlsxrb.build} ends.
    #
    # @example Add a sheet and write to it later
    #   Xlsxrb.build do |workbook|
    #     summary = workbook.sheet("Summary")
    #     workbook.sheet("Data") { |sheet| sheet.row([1, 2]) }
    #     summary.row(["Rows", 1])
    #   end
    #
    # @param name [String, Symbol, nil] Sheet name (max 31 chars, no forbidden chars `[ ] * ? / \ :`).
    # @param state [Symbol, nil] Sheet visibility state (:visible, :hidden, :very_hidden).
    # @param tab_color [String, Hash, Symbol, nil] Tab color hex string (e.g. "FF0000") or hash options.
    # @param code_name [String, Symbol, nil] Internal VBA code name of the sheet.
    # @param opts [Hash] Additional sheet properties.
    # @yield [sheet_builder]
    # @yieldparam sheet_builder [Xlsxrb::WorksheetBuilder]
    # @return [WorksheetBuilder] The builder of the new sheet, the same object that {#[]}
    #   returns for it.
    # @raise [ArgumentError] If sheet name violates Excel limits in strict mode.
    # @api public
    #: (?(String | Symbol)? name, ?state: Symbol?, ?tab_color: String | Hash[Symbol, untyped] | Symbol | nil, ?code_name: String | Symbol | nil, **untyped opts) ?{ (WorksheetBuilder) -> void } -> WorksheetBuilder
    def sheet(name = nil, state: nil, tab_color: nil, code_name: nil, **opts)
      check_open!
      name = DslHelpers.sheet_name(name) || DslHelpers.free_sheet_name(@sheet_builders.size + 1, @sheet_name_keys)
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

      if active
        @active_sheet = Elements.frozen_value(name)
        @workbook_view.delete(:active_sheet_index)
      end

      sheet_builder = WorksheetBuilder.new(
        name,
        strict_excel_mode: @strict_excel_mode,
        state: state,
        style_log: @style_log,
        seen_table_names: @seen_table_names,
        seen_table_display_names: @seen_table_display_names,
        existing_defined_names: @defined_names,
        defined_name_keys: @defined_name_keys,
        sheet_rows: ->(sheet, row) { @sheet_builders.find { |builder| builder.name.casecmp?(sheet) }&.row_values(row) }
      )
      sheet_builder.code_name = code_name if code_name
      sheet_builder.tab_color = tab_color if tab_color
      sheet_builder.sheet_properties(**opts) unless opts.empty?
      @sheet_builders << sheet_builder
      @sheet_name_keys[name_key] = true
      yield sheet_builder if block_given?
      sheet_builder
    end

    # Returns the {WorksheetBuilder} of a sheet of this workbook. Without an argument, it
    # returns the builder of the current sheet (the sheet added last), and adds a sheet
    # when the workbook has none.
    #
    # @example Write to a sheet that was added earlier
    #   Xlsxrb.build do |workbook|
    #     workbook.sheet("Summary")
    #     workbook.sheet("Data") { |sheet| sheet.row([1, 2]) }
    #     workbook["Summary"].row(["Rows", 1])
    #   end
    #
    # @param name_or_index [String, Symbol, Integer, nil] Sheet name or 0-based sheet index.
    # @yield [sheet_builder]
    # @yieldparam sheet_builder [Xlsxrb::WorksheetBuilder]
    # @return [WorksheetBuilder]
    # @raise [ArgumentError] If the workbook has no sheet with that name or at that index.
    # @api public
    #: (?String | Symbol | Integer | nil name_or_index) ?{ (WorksheetBuilder) -> void } -> WorksheetBuilder
    def [](name_or_index = nil)
      sheet_builder = if name_or_index.nil?
                        @sheet_builders.last || sheet
                      elsif name_or_index.is_a?(Integer)
                        @sheet_builders[name_or_index] || raise(ArgumentError, "Sheet index #{name_or_index} out of bounds")
                      else
                        name = Ooxml::Utils.utf8_text(name_or_index.to_s)
                        @sheet_builders.find { |sb| sb.name == name } || raise(ArgumentError, "Sheet '#{name}' does not exist. Create it with sheet.")
                      end
      yield sheet_builder if block_given?
      sheet_builder
    end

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
    # @param comment [String, nil] Comment that Excel shows for the name in its Name Manager.
    # @return [void]
    # @api public
    #: (String name, ?untyped value, ?sheet: String?, ?scope: (String | Symbol)?, ?hidden: bool, ?columns: untyped, ?rows: untyped, ?range: untyped, ?comment: String?) -> void
    def defined_name(name, value = nil, sheet: nil, scope: nil, hidden: false, columns: nil, rows: nil, range: nil, comment: nil)
      check_open!
      DslHelpers.check_option_types(:defined_name, { hidden: hidden, sheet: sheet, comment: comment })
      local_sheet = DslHelpers.resolve_defined_name_scope(scope)
      name = Ooxml::Utils.utf8_text(name.to_s) if name.is_a?(String) || name.is_a?(Symbol)
      if @strict_excel_mode
        DslHelpers.validate_defined_name!(name)
        key = DslHelpers.defined_name_key!(name, local_sheet, @defined_name_keys)
      end
      normalized_val = DslHelpers.normalize_defined_name_value(value, sheet: sheet, columns: columns, rows: rows, range: range)
      ExcelInput.check_formulas("the defined name #{name}", normalized_val, :name) if @strict_excel_mode
      ExcelInput.check_length("The comment of the defined name #{name}", :name_comment, comment) if @strict_excel_mode
      entry = { name: name, value: normalized_val, hidden: hidden }
      entry[:local_sheet_name] = local_sheet if local_sheet
      entry[:comment] = Ooxml::Utils.utf8_text(comment.to_s) if comment
      @defined_names << entry
      @defined_name_keys[key] = true if key
    end

    # Returns workbook-level defined names.
    #
    # @return [Array<Elements::DefinedName>]
    # @api public
    #: () -> Array[Elements::DefinedName]
    def defined_names
      @defined_names.map { |dn| dn.is_a?(Elements::DefinedName) ? dn : Elements::DefinedName.new(**dn) }.freeze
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
        check_open!
        @workbook_protection = DslHelpers.normalize_workbook_protection(opts)
        @settings.called(:workbook_protection)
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

      check_open!
      validated = DslHelpers.check_option_types(:core_properties, DslHelpers.validate_strict_keywords(Elements::CoreProperties, opts))
      validated[:created] = Elements::CoreProperties.parse_timestamp(validated[:created], name: :created) if validated.key?(:created)
      validated[:modified] = Elements::CoreProperties.parse_timestamp(validated[:modified], name: :modified) if validated.key?(:modified)
      @core_properties.merge!(validated)
      @settings.called(:core_properties)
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

      check_open!
      @app_properties.merge!(DslHelpers.normalize_app_properties(opts))
      ExcelInput.check_app_version(@app_properties[:app_version]) if @strict_excel_mode
      @settings.called(:app_properties)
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
      @app_properties = DslHelpers.normalize_app_properties(props)
      ExcelInput.check_app_version(@app_properties[:app_version]) if @strict_excel_mode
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
    #: (String name, String | Numeric | bool | Time | Date value, ?type: ::Symbol?, ?link_target: String?) -> void
    def custom_property(name, value, type: nil, link_target: nil)
      check_open!
      raise ArgumentError, "custom property value must not be nil" if value.nil?

      DslHelpers.check_option_types(:custom_property, { link_target: link_target })

      name = DslHelpers.given_name("the name of a custom property", name)
      if @strict_excel_mode
        DslHelpers.check_custom_property_name!(name, @custom_property_names)
        ExcelInput.check_custom_property(name)
      end
      DslHelpers.warn_custom_property_value(value, type)

      prop = Elements::CustomProperty.new(name: name, value: value, type: type, link_target: link_target)
      @custom_property_names[name.downcase] = name
      DslHelpers.add_custom_property(@custom_properties, prop)
    end

    # Returns custom document properties.
    #
    # @return [Hash<String, Elements::CustomProperty>]
    # @api public
    #: () -> Hash[String, Elements::CustomProperty]
    def custom_properties
      @custom_properties.dup.freeze
    end

    private

    # Builds the workbook for {Xlsxrb.build} and closes the builder, so that a sheet or style
    # defined afterwards raises instead of being left out of the workbook without notice.
    #: () -> Elements::Workbook
    def finish
      workbook = build
      @closed = true
      @sheet_builders.each(&:close)
      if @strict_excel_mode
        indexes = workbook.sheets.flat_map { |ws| ExcelInput.format_indexes(rules: ws.conditional_formats, tables: ws.tables, filters: ws.filter_columns, sort_state: ws.sort_state) }
        ExcelInput.check_format_indexes(indexes, workbook.styles.differential_formats.size)
        ExcelInput.check_style_index(@last_style_index, workbook.styles.cell_formats.size)
      end
      workbook
    end

    #: () -> void
    def check_open!
      raise Error, "The workbook is built: configure it and define its sheets and styles inside the block given to Xlsxrb.build" if @closed
    end

    # Returns the workbook as defined so far.
    #
    # @return [Elements::Workbook]
    # @raise [ArgumentError] If workbook contains zero sheets in strict mode.
    #: () -> Elements::Workbook
    def build
      if @strict_excel_mode
        raise ArgumentError, "Workbook must contain at least one sheet (Excel limitation)" if @sheet_builders.empty?
        raise ArgumentError, "Workbook must contain at least one visible sheet (Excel limitation)" if @sheet_builders.none? { |sb| sb.state == :visible }
      end

      @sheet_builders.each(&:name_pivot_fields)

      # Process styles from all sheets and collect style definitions
      processed_sheets, styles_definition = process_styles(@sheet_builders.map(&:snapshot))

      # Auto-register print_area and print_titles defined names from sheet builders if not explicitly defined
      @sheet_builders.each do |sb|
        set_print_area(sb.print_area, sheet: sb.name) if sb.print_area && @defined_names.none? { |dn| dn[:name] == "_xlnm.Print_Area" && dn[:local_sheet_name] == sb.name }
        register_print_titles(rows: sb.print_titles.rows, columns: sb.print_titles.columns, sheet: sb.name) if sb.print_titles && @defined_names.none? { |dn| dn[:name] == "_xlnm.Print_Titles" && dn[:local_sheet_name] == sb.name }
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

      dns = resolve_defined_names(@defined_names, processed_sheets)
      if @strict_excel_mode && !dns.empty?
        all_tables = processed_sheets.flat_map(&:tables)
        DslHelpers.check_table_defined_name_collisions!(all_tables, dns)
      end

      # Name the pictures as they are named in the file, which has each picture once.
      media_names = {} #: Hash[[String, String?], String]
      final_sheets = processed_sheets.map do |ws|
        if ws.images.empty?
          ws
        else
          renumbered = ws.images.map do |img|
            ext = File.extname(img.filename).delete_prefix(".").downcase
            ext = "png" if ext.empty?
            target_name = media_names[[ext, img.data]] ||= "image#{media_names.size + 1}.#{ext}"
            img.filename == target_name ? img : img.with(filename: target_name)
          end
          ws.with(images: renumbered)
        end
      end

      # Default tab_selected: true on the effective active sheet when no sheet specifies it.
      if !final_sheets.empty? && final_sheets.none? { |ws| ws.sheet_view&.tab_selected? }
        selected_idx = active_tab_idx || 0
        if (selected_ws = final_sheets[selected_idx])
          sv_h = selected_ws.sheet_view ? selected_ws.sheet_view.to_h : {}
          final_sheets[selected_idx] = selected_ws.with(sheet_view: Elements::SheetView.new(**sv_h, tab_selected: true))
        end
      end

      # Background and header or footer images take the part names they are written to, which are
      # the paths a loaded workbook reports for them (ADR 0010).
      hf_media_idx = 0
      final_sheets = final_sheets.each_with_index.map do |ws, sheet_idx|
        updates = {} #: Hash[Symbol, untyped]
        if (bg = ws.background_image) && bg.data && !bg.data.empty?
          updates[:background_image] = bg.with(path: Ooxml::WorkbookWriter.background_media_path(sheet_idx + 1, media_extension_of(bg)))
        end
        unless ws.header_footer_images.empty?
          updates[:header_footer_images] = ws.header_footer_images.map do |img|
            next img if img.data.nil? || img.data.empty?

            hf_media_idx += 1
            img.with(path: Ooxml::WorkbookWriter.header_footer_media_path(hf_media_idx, media_extension_of(img)))
          end
        end
        updates.empty? ? ws : ws.with(**updates)
      end

      # Assign sequential table IDs and ECMA-376 defaults across the workbook.
      table_id = 0
      taken_names = DslHelpers.taken_table_names(final_sheets.flat_map(&:tables).map(&:to_h), dns.map(&:to_h))
      final_sheets = final_sheets.map do |ws|
        next ws if ws.tables.empty?

        norm_tables = ws.tables.map do |tbl|
          table_id += 1
          updates = {} #: Hash[Symbol, untyped]
          updates[:id] = tbl.id || table_id
          # The name that the writer gives a table without one.
          updates[:name] = tbl.name || DslHelpers.free_table_name(table_id, taken_names)
          updates[:display_name] = tbl.display_name || updates[:name]
          filter_ref = DslHelpers.table_filter_ref(tbl.ref, tbl.totals_row_count) if tbl.ref
          updates[:auto_filter] = ({ ref: filter_ref } if filter_ref && tbl.header_row_shown? && tbl.auto_filter != false) unless tbl.auto_filter.is_a?(Hash)
          updates[:header_row_count] = nil if tbl.header_row_count == 1
          updates[:totals_row_count] = nil if tbl.totals_row_count.eql?(0)
          updates[:style_info] = written_table_style_info(tbl)
          tbl.with(**updates)
        end
        ws.with(tables: norm_tables)
      end

      final_sheets = final_sheets.map { |ws| with_written_settings(ws) }

      # Extract inline conditional-format DXFs into workbook styles and populate defaults.
      final_sheets, styles_definition = normalize_conditional_formats(final_sheets, styles_definition)

      # The stylesheet of the workbook is read from the stylesheet part the workbook is written with,
      # so it is the stylesheet of the workbook that is loaded from the written file (ADR 0010).
      styles = Ooxml::StylesParser.parse(Ooxml::WorkbookWriter.styles_xml(styles_definition))
      # Each sheet refers to that stylesheet, as a loaded sheet refers to the stylesheet of its workbook.
      final_sheets = final_sheets.map { |ws| ws.with(styles: styles) }

      Elements::Workbook.new(
        sheets: final_sheets,
        styles: styles,
        unmapped_data: {},
        defined_names: dns,
        workbook_properties: @workbook_properties,
        workbook_view: wb_view,
        calc_properties: @calc_properties,
        core_properties: DslHelpers.written_core_properties(@core_properties),
        app_properties: DslHelpers.written_app_properties(@app_properties),
        custom_properties: @custom_properties.values,
        workbook_protection: @workbook_protection
      )
    end

    # The attributes of a sheet that are written without the values that a file means without them.
    WRITTEN_SETTINGS = %i[page_setup print_options header_footer sheet_format].freeze
    # The options of a rule that are written without a default value. bold: false is no default: it
    # makes the text of a bold cell regular.
    WRITTEN_RULE_OPTIONS = %i[stop_if_true equal_average percent bottom pivot formulas color_scale data_bar].freeze
    # The flags of a data validation, which are off when the file leaves them out.
    VALIDATION_FLAGS = %i[allow_blank show_input_message show_error_message hide_drop_down].freeze
    private_constant :WRITTEN_SETTINGS, :WRITTEN_RULE_OPTIONS, :VALIDATION_FLAGS

    # The sheet with its settings as a loaded sheet reports them (ADR 0010).
    #: (Elements::Worksheet sheet) -> Elements::Worksheet
    def with_written_settings(sheet)
      updates = WRITTEN_SETTINGS.to_h { |name| [name, sheet.public_send(name)&.then { |part| DslHelpers.without_defaults(part) }] }
      updates[:data_validations] = sheet.data_validations.map do |rule|
        # A text that is not to be shown needs its flag, as a rule without the flag shows its texts.
        kept = [(:show_input_message if rule.prompt || rule.prompt_title), (:show_error_message if rule.error || rule.error_title)]
        DslHelpers.without_defaults(rule, VALIDATION_FLAGS - kept)
      end
      updates[:conditional_formats] = sheet.conditional_formats.map do |rule|
        rule = DslHelpers.without_defaults(rule, WRITTEN_RULE_OPTIONS)
        rule.to_h[:above_average] ? rule.with(above_average: nil) : rule
      end
      updates[:shapes] = sheet.shapes.map { |shape| written_shape(shape) }
      updates[:sheet_protection] = written_protection(sheet.sheet_protection) if sheet.sheet_protection
      updates[:sheet_properties] = written_sheet_properties(sheet.sheet_properties) if sheet.sheet_properties
      sheet.with(**updates)
    end

    # A shape without the options that are off or empty, which a loaded shape does not have.
    #: (Elements::Shape shape) -> Elements::Shape
    def written_shape(shape)
      held = shape.to_h
      written = DslHelpers.written_shape(held)
      written == held ? shape : Elements::Shape.new(**written)
    end

    # A protection says whether it is on, so that flag stays; one that is off and says no more is none.
    #: (Elements::SheetProtection protection) -> Elements::SheetProtection?
    def written_protection(protection)
      flags = protection.to_h.select { |_name, value| [true, false].include?(value) }.keys
      held = DslHelpers.without_defaults(protection, flags).with(sheet: protection.sheet?)
      held unless held.to_h.compact == { sheet: false }
    end

    # A loaded sheet has these flags one by one and in the Hashes that leave in 0.4.0.
    #: (Elements::SheetProperties properties) -> Elements::SheetProperties
    def written_sheet_properties(properties)
      flags = properties.to_h.compact
      outline = flags.slice(*DslHelpers::OUTLINE_PROPERTY_KEYS)
      page = flags.slice(:fit_to_page, :auto_page_breaks)
      flags.delete_if { |_name, value| value == "" }
      Elements::SheetProperties.new(**flags, outline_properties: (outline unless outline.empty?), page_setup_properties: (page unless page.empty?))
    end

    # The style of a table as the writer writes it and a loaded table reports it: the default style
    # name when none is given, and row stripes unless they are turned off. false is a table without a style.
    #: (Elements::Table table) -> Elements::TableStyleInfo?
    def written_table_style_info(table)
      return nil if table.style_info == false

      given = table.style_info ? table.style_info.to_h.compact : {} #: Hash[Symbol, untyped]
      Elements::TableStyleInfo.new(name: Ooxml::WorkbookWriter::DEFAULT_TABLE_STYLE_NAME, show_row_stripes: true, **given)
    end

    # The extension the image is written with.
    #: (untyped image) -> String
    def media_extension_of(image)
      (image.extension || "png").to_s.downcase
    end

    #: ((String | Symbol)? range, ?sheet: String?) -> String?
    def set_print_area(range, sheet: nil)
      sheet_name = sheet || @sheet_builders.last&.name || "Sheet1"
      DslHelpers.remove_defined_name(@defined_names, @defined_name_keys, "_xlnm.Print_Area", sheet_name)
      defined_name("_xlnm.Print_Area", DslHelpers.print_area_formula(sheet_name, range), scope: sheet_name) if range
      range&.to_s
    end

    #: (rows: String?, columns: String?, sheet: String) -> void
    def register_print_titles(rows:, columns:, sheet:)
      DslHelpers.remove_defined_name(@defined_names, @defined_name_keys, "_xlnm.Print_Titles", sheet)
      defined_name("_xlnm.Print_Titles", DslHelpers.print_titles_formula(sheet, rows, columns), scope: sheet)
      nil
    end

    #: (untyped names, untyped sheets) -> untyped
    def resolve_defined_names(names, sheets)
      places = DslHelpers.sheet_places(sheets.map(&:name))
      names.map do |dn|
        resolved = dn.dup
        if dn[:local_sheet_name]
          idx = places[DslHelpers.excel_name_key(dn[:local_sheet_name].to_s)]
          raise ArgumentError, "Defined name #{dn[:name].inspect} references unknown scope sheet #{dn[:local_sheet_name].inspect}" if idx.nil?

          resolved[:local_sheet_id] = idx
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
      inline_styles = sheets.map(&:inline_styles).inject({}, :merge) #: Hash[untyped, untyped]
      sheets.each do |sheet|
        sheet.frame.columns.each do |col|
          raw_col_style = col.style_index
          next unless raw_col_style.is_a?(Hash)

          inline_name = "__inline_col_#{raw_col_style.hash}"
          next if all_style_builders.key?(inline_name)

          all_style_builders[inline_name] = inline_styles.fetch(raw_col_style)[1]
        end

        sheet.rows.each do |row|
          raw_row_style = row.style
          next unless raw_row_style.is_a?(Hash)

          inline_name = "__inline_row_#{raw_row_style.hash}"
          next if all_style_builders.key?(inline_name)

          all_style_builders[inline_name] = inline_styles.fetch(raw_row_style)[1]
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
      # The largest style index that is given, which the workbook must have.
      last_style_index = -1
      sheets.each do |sheet|
        sheet.frame.columns.each do |col|
          DslHelpers.check_style_name!(col.style_index, all_style_builders)
          last_style_index = [last_style_index, col.style_index].max if col.style_index.is_a?(Integer)
          use_style_version(col.style_index, sheet.column_style_clocks[col.index], versions, used_versions) unless versions.empty?
        end
        sheet.rows.each do |row|
          DslHelpers.check_style_name!(row.style, all_style_builders)
          last_style_index = [last_style_index, row.style].max if row.style.is_a?(Integer)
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
                  last_style_index = [last_style_index, style].max if style.is_a?(Integer)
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
              last_style_index = [last_style_index, styles].max if styles.is_a?(Integer)
              checked_style = styles
            end
            use_style_version(style_key, row.clock, versions, used_versions) unless versions.empty?
            values.each { |value| add_date_variant(value, style_key, row.clock, versions, all_style_builders, version_builders, date_variants, variant_builders) } if style_key.is_a?(String)
          end
        end
      end
      @last_style_index = last_style_index
      version_builders.each { |key, builder| all_style_builders[key] ||= builder if used_versions.key?(key) }
      variant_builders.each { |name, builder| all_style_builders[name] ||= builder }

      is_date1904 = @workbook_properties[:date1904] ? true : false
      if all_style_builders.empty? && @named_cell_styles.empty? && sheets.none?(&:inherited_styles?)
        styles_def = if @default_font
                       temp_writer = Ooxml::Writer.new(default_font: @default_font)
                       extract_styles_from_writer(temp_writer)
                     else
                       {}
                     end
        styles_obj = Elements::Styles.new(styles_def)
        number_formats = style_number_formats(styles_obj)
        named_sheets = sheets.map { |s| s.worksheet(nil, nil, styles: styles_obj, date1904: is_date1904, number_formats: number_formats) }
        return [named_sheets, styles_def]
      end

      # Create a temporary writer to register styles and get numeric IDs
      temp_writer = Ooxml::Writer.new(default_font: @default_font)
      style_name_to_id = {}
      named_builders = {}
      named_xf_ids = {} #: Hash[String, Integer]
      @named_cell_styles.each do |entry|
        named_xf_ids[entry[:name]], style_id = StyleBuilder.register_named_cell_style(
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

        style_id = builder.register_with(temp_writer, xf_id: DslHelpers.named_xf_id(name.to_s, named_xf_ids))
        style_name_to_id[name.to_s] = style_id
      end

      # Capture the style definitions from the temporary writer
      styles_definition = extract_styles_from_writer(temp_writer)
      styles_obj = Elements::Styles.new(styles_definition)
      number_formats = style_number_formats(styles_obj)

      # Build all sheets with resolved style IDs and style inheritance
      updated_sheets = sheets.map do |sheet|
        col_style_map = {}

        new_columns = sheet.frame.columns.map do |col|
          raw_col_style = col.style_index
          resolved_col_style = if raw_col_style.is_a?(Hash)
                                 inline_name = "__inline_col_#{raw_col_style.hash}"
                                 style_name_to_id[inline_name]
                               elsif (raw_col_style.is_a?(String) || raw_col_style.is_a?(Symbol)) && style_name_to_id.key?(raw_col_style.to_s)
                                 col_key = style_version(raw_col_style.to_s, sheet.column_style_clocks[col.index], versions)
                                 style_name_to_id[col_key]
                               else
                                 raw_col_style
                               end

          col_style_map[col.index] = WorksheetBuilder::PendingRow.style_index_of(resolved_col_style) if resolved_col_style
          if resolved_col_style == col.style_index
            col
          else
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
              unmapped_data: col.unmapped_data,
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
          style_lookup = styles.is_a?(Array)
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

            raw_cell_style = style
            unless date_variants.empty?
              cell_value = value.is_a?(Elements::Formula) ? value.cached_value : value
              if (cell_value.is_a?(Date) || cell_value.is_a?(Time)) && (style.is_a?(String) || style.is_a?(Symbol))
                date_variant = date_variants[[style_version(style.to_s, row_clock, versions), cell_value.is_a?(Time) || cell_value.is_a?(DateTime)]]
                raw_cell_style = date_variant.first if date_variant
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
                                    last_resolved_style = (style_key.is_a?(String) && style_name_to_id[style_key]) || WorksheetBuilder::PendingRow.style_index_of(raw_cell_style)
                                  end

            number_format = WorksheetBuilder::PendingRow.number_format_of(resolved_cell_style, number_formats)
            valid = all_valid || Elements::Cell.valid_coordinates?(row_index, col_index)

            cells << if valid && !value.is_a?(Elements::Formula)
                       # A valid cell has no errors, so it skips the checks of Cell.new.
                       value = WorksheetBuilder::PendingRow.stored_value(value, is_date1904)
                       Elements::Cell.fast_create(row_index, col_index, value, resolved_cell_style, nil, Elements::Cell._raw_value_for(value), number_format, is_date1904)
                     else
                       WorksheetBuilder::PendingRow.cell(row_index, col_index, value, resolved_cell_style, number_format, valid, is_date1904)
                     end
            col_index += 1
          end

          row.to_row(sheet.attach_links(cells), resolved_row_style)
        end

        sheet.worksheet(new_rows, new_columns, styles: styles_obj, date1904: is_date1904)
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

    # Returns the number format of each cell format of +styles+, by style index. A
    # workbook without styles is written with the default cell format alone.
    #: (Elements::Styles styles) -> Array[String?]
    def style_number_formats(styles)
      count = styles.cell_formats.size
      return [Ooxml::Utils::BUILTIN_NUM_FMT_CODES[0]].freeze if count.zero?

      Array.new(count) { |index| styles.number_format(index) }.freeze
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
        num_fmts: writer.num_fmts.dup
      }
      if @named_cell_styles.any?
        result[:cell_style_xfs] = writer.cell_style_xfs.dup
        result[:cell_styles] = writer.cell_style_names.dup
      end
      result
    end

    #: (Array[Elements::Worksheet] sheets, Hash[Symbol, untyped] styles_def) -> [Array[Elements::Worksheet], Hash[Symbol, untyped]]
    def normalize_conditional_formats(sheets, styles_def)
      return [sheets, styles_def] if sheets.all? { |ws| ws.conditional_formats.empty? }

      dxfs = (styles_def[:dxfs] || []).map { |d| d.is_a?(Elements::DifferentialFormat) ? d : Elements::DifferentialFormat.new(**d) }
      places = dxfs.each_with_index.with_object({}) { |(dxf, index), held| held[dxf] ||= index } #: Hash[Elements::DifferentialFormat, Integer]
      updated_sheets = sheets.map do |ws|
        next ws if ws.conditional_formats.empty?

        priorities = DslHelpers.rule_priorities(ws.conditional_formats.map(&:priority))
        norm_cfs = ws.conditional_formats.each_with_index.map do |cf, idx|
          opts = cf.options ? cf.options.dup : {}
          opts.delete(:dxf)
          opts.delete(:format_id)
          opts.delete(:formula)
          priority = priorities[idx]
          dxf_id = cf.differential_format_id

          # The font and fill options leave the rule whether or not they are its format: a
          # rule with dxf: or differential_format_id: is written without them.
          rule_dxf = DslHelpers.extract_dxf_from_rule!(opts)
          unless dxf_id
            raw_dxf = cf.options&.dig(:dxf) || rule_dxf
            if raw_dxf && !raw_dxf.empty?
              dxf_hash = DslHelpers.dxf_keywords(raw_dxf.to_h)
              if dxf_hash[:fill].is_a?(Hash)
                fill = dxf_hash[:fill].dup
                fill[:fg_color] = { rgb: fill[:fg_color] } if fill[:fg_color].is_a?(String)
                fill[:bg_color] = { rgb: fill[:bg_color] } if fill[:bg_color].is_a?(String)
                dxf_hash[:fill] = fill
              end
              dxf_obj = Elements::DifferentialFormat.new(**dxf_hash)
              dxf_id = places[dxf_obj]
              unless dxf_id
                dxfs << dxf_obj
                dxf_id = places[dxf_obj] = dxfs.size - 1
              end
            end
          end

          formulas = cf.formulas

          color_scale = cf.color_scale
          data_bar = cf.data_bar
          if cf.type == :color_scale && color_scale.nil?
            colors = (opts.delete(:colors) || %w[FFF8696B FFFFEB84 FF63BE7B]).map { |c| Elements::Color.normalize(c) }
            cfvos = colors.size == 2 ? [{ type: :min }, { type: :max }] : [{ type: :min }, { type: :percent, val: "50" }, { type: :max }]
            color_scale = { cfvo: cfvos, colors: colors }
          elsif cf.type == :data_bar && data_bar.nil?
            db_color = Elements::Color.normalize(opts.delete(:color) || "FF5A8DD4")
            data_bar = { cfvo: [{ type: :min }, { type: :max }], color: db_color }
          elsif cf.type == :data_bar && data_bar.is_a?(Hash)
            # A bar given as a Hash holds the thresholds and the color that the file gets where it
            # names none, as the bar read back from the file does. A color given beside the Hash
            # stays where it is.
            defaults = { cfvo: [{ type: :min }, { type: :max }] }
            defaults[:color] = Elements::Color.normalize("FF5A8DD4") unless opts[:color]
            data_bar = defaults.merge(data_bar.compact)
          end

          cf.with(
            priority: priority,
            dxf_id: dxf_id,
            formulas: formulas,
            color_scale: color_scale,
            data_bar: data_bar,
            icon_set: cf.icon_set || (DslHelpers.normalize_icon_set(nil, :three_arrows) if cf.type == :icon_set),
            options: opts.empty? ? nil : opts
          )
        end
        ws.with(conditional_formats: norm_cfs)
      end

      new_styles = dxfs.empty? ? styles_def : styles_def.merge(dxfs: dxfs)
      [updated_sheets, new_styles]
    end
  end
end
