# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Represents an entire in-memory XLSX workbook.
    #
    # @example Access sheets
    #   workbook = Xlsxrb.load("report.xlsx")
    #   sheet = workbook.sheet(0) # or workbook["Sheet1"]
    #   workbook.each { |s| puts s.name }
    #
    # @api public
    class Workbook
      [Enumerable].each { |m| include m }

      include ValueObject
      singleton_class.prepend(GivenValues)

      value_attributes :sheets, :shared_strings, :styles, :unmapped_data, :errors, :defined_names, :workbook_properties, :workbook_view, :calculation_properties, :core_properties, :app_properties, :workbook_protection, :custom_properties

      # Worksheets in this workbook.
      attr_reader :sheets #: Array[Elements::Worksheet]
      # Shared strings table entries.
      # @api private
      attr_reader :shared_strings #: Array[String | Elements::RichText]
      # Workbook stylesheet definitions.
      attr_reader :styles #: Elements::Styles
      # Preserved OpenXML workbook attributes or parts not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Defined names declared on this workbook.
      attr_reader :defined_names #: Array[Elements::DefinedName]
      # Workbook-level properties (<workbookPr>).
      attr_reader :workbook_properties #: Elements::WorkbookProperties
      # Workbook window and tab view settings (<workbookView>).
      attr_reader :workbook_view #: Elements::WorkbookView
      # Dublin Core document properties (docProps/core.xml).
      attr_reader :core_properties #: Elements::CoreProperties
      # Application document properties (docProps/app.xml).
      attr_reader :app_properties #: Elements::AppProperties
      # Workbook protection settings (<workbookProtection>), or nil.
      attr_reader :workbook_protection #: Elements::WorkbookProtection?
      # User-defined custom document properties keyed by property name.
      attr_reader :custom_properties #: Hash[String, Elements::CustomProperty]

      STALE_UNMAPPED_KEYS = %i[
        defined_names workbook_properties workbook_view calculation_properties core_properties app_properties workbook_protection custom_properties
      ].freeze
      VALID_SHEET_STATES = %i[visible hidden very_hidden].freeze
      MERGE_RANGE_PATTERN = /\A[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?\z/
      # The worksheet readers that return a value object with declared attribute types.
      SHEET_SETTINGS = %i[page_setup page_margins header_footer print_options sheet_view sheet_format sheet_properties].freeze
      # The parts of a sheet that hold enumeration values, each with the name for messages.
      SHEET_PARTS = {
        page_setup: "page_setup", sheet_view: "sheet_view", freeze_pane: "freeze_pane", split_pane: "split_pane", selections: "selection",
        phonetic_properties: "phonetic_properties", sort_state: "sort_state", filter_columns: "filter_column", data_validations: "data_validation",
        conditional_formats: "conditional_format", tables: "table", sparkline_groups: "sparkline_group", charts: "chart", shapes: "shape",
        images: "image", pivot_tables: "pivot_table", header_footer_images: "header_footer_image", comments: "comment"
      }.freeze
      # The parts of a sheet with typed options, each with the builder method that takes them.
      TYPED_PARTS = {
        sheet_protection: :sheet_protection, protected_ranges: :protected_range, sort_state: :sort_state, data_validations: :data_validation,
        conditional_formats: :conditional_format, tables: :table, comments: :comment, threaded_comments: :threaded_comment,
        ignored_errors: :ignored_error, images: :image, shapes: :shape
      }.freeze
      # The entries of the styles that hold enumeration values, each with the name for messages.
      STYLE_PARTS = {
        fonts: "font", fills: "fill", borders: "border", cell_formats: "cell_format", cell_style_formats: "cell_style_format",
        differential_formats: "differential_format", table_styles: "table_style"
      }.freeze
      # The attributes of a sheet that hold any object they are given, each with the class it needs.
      PART_CLASSES = {
        rows: :Row, columns: :Column, images: :Image, tables: :Table, conditional_formats: :ConditionalFormat,
        sparkline_groups: :SparklineGroup
      }.freeze
      # The attributes of a cell format that name an entry of another list of the styles, each with that
      # list and the number of entries a file has when the list is empty.
      FORMAT_PARTS = { font_id: [:fonts, 1].freeze, fill_id: [:fills, 2].freeze, border_id: [:borders, 1].freeze }.freeze
      private_constant :SHEET_SETTINGS, :SHEET_PARTS, :TYPED_PARTS, :STYLE_PARTS, :FORMAT_PARTS, :PART_CLASSES
      private_constant :STALE_UNMAPPED_KEYS, :VALID_SHEET_STATES, :MERGE_RANGE_PATTERN

      # @param sheets [Array<Elements::Worksheet>] Worksheets in the workbook.
      # @param shared_strings [Array<String, Elements::RichText>] Shared strings table.
      # @param styles [Elements::Styles, Hash, nil] Styles definition.
      # @param unmapped_data [Hash] Additional metadata for round-tripping.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      # @param defined_names [Array<Hash>, nil] Defined names list.
      # @param workbook_properties [Elements::WorkbookProperties, Hash, nil] Workbook properties.
      # @param workbook_view [Elements::WorkbookView, Hash, nil] Workbook view settings.
      # @param calculation_properties [Elements::CalculationProperties, Hash, nil] Workbook calculation properties.
      # @param core_properties [Elements::CoreProperties, Hash, nil] Core properties.
      # @param app_properties [Elements::AppProperties, Hash, nil] App properties.
      # @param workbook_protection [Elements::WorkbookProtection, Hash, nil] Workbook protection.
      # @param custom_properties [Hash, Array, nil] Custom properties.
      # @param date1904 [Boolean] Whether the workbook uses the 1904 date system.
      #: (?sheets: Array[Elements::Worksheet], ?shared_strings: Array[String | Elements::RichText], ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?unmapped_data: Hash[untyped, untyped]?, ?errors: Array[Elements::ValidationError | String]?, ?defined_names: Array[untyped]?, ?workbook_properties: (Elements::WorkbookProperties | Hash[Symbol, untyped])?, ?workbook_view: (Elements::WorkbookView | Hash[Symbol, untyped])?, ?calculation_properties: (Elements::CalculationProperties | Hash[Symbol, untyped])?, ?core_properties: (Elements::CoreProperties | Hash[Symbol, untyped])?, ?app_properties: (Elements::AppProperties | Hash[Symbol, untyped])?, ?workbook_protection: (Elements::WorkbookProtection | Hash[Symbol, untyped])?, ?custom_properties: (Hash[String, Elements::CustomProperty] | Hash[untyped, untyped] | Array[untyped])?, ?date1904: bool) -> void
      def initialize(sheets: [], shared_strings: [], styles: nil, unmapped_data: {}, errors: nil, defined_names: nil,
                     workbook_properties: nil, workbook_view: nil, calculation_properties: nil,
                     core_properties: nil, app_properties: nil, workbook_protection: nil,
                     custom_properties: nil, date1904: false)
        unmapped_data ||= EMPTY_HASH
        properties = record(WorkbookProperties, workbook_properties || unmapped_data[:workbook_properties])
        properties = properties.with(date1904: true) if date1904 && !properties.date1904?

        @sheets = sheets.freeze
        @shared_strings = Elements.frozen_value(shared_strings.freeze)
        @styles = case styles
                  when Styles then styles
                  else Styles.new(styles)
                  end
        @unmapped_data = Elements.frozen_value(unmapped_data)
        @errors = (ValidationError.list(errors).freeze if errors) #: Array[Elements::ValidationError]?
        @defined_names = (defined_names || unmapped_data[:defined_names] || []).map { |name| in_named_sheet(record(DefinedName, name)) }.freeze
        @workbook_properties = properties
        @workbook_view = record(WorkbookView, workbook_view || unmapped_data[:workbook_view])
        @calculation_properties = record(CalculationProperties, calculation_properties || unmapped_data[:calculation_properties])
        @core_properties = record(CoreProperties, core_properties || unmapped_data[:core_properties])
        @app_properties = record(AppProperties, app_properties || unmapped_data[:app_properties])
        protection = workbook_protection || unmapped_data[:workbook_protection]
        @workbook_protection = (record(WorkbookProtection, protection) if protection)
        @custom_properties = custom_property_list(custom_properties || unmapped_data[:custom_properties]).to_h { |property| [property.name, property] }.freeze
        freeze
      end

      # Iterate over worksheets.
      #
      # @example
      #   workbook.each do |sheet|
      #     puts sheet.name
      #   end
      #
      # @yield [sheet]
      # @yieldparam sheet [Elements::Worksheet]
      # @return [Enumerator, self]
      #: () { (Elements::Worksheet) -> void } -> self
      #: () -> Enumerator[Elements::Worksheet, self]
      def each(&)
        return to_enum(:each) { size } unless block_given?

        sheets.each(&)
        self
      end

      # Returns the number of worksheets in this workbook.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def size
        sheets.size
      end
      alias length size

      # Returns whether this workbook contains no worksheets.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        sheets.empty?
      end

      # Returns the validation errors of this workbook.
      # When +errors:+ was not explicitly provided at construction, validates the workbook
      # on demand against Excel specification limits across sheets, rows, columns, and cells, and for
      # what else Excel does not open a file with, as +strict_excel_mode+ of {Xlsxrb.build} does. A workbook
      # that is loaded can have errors, and is written as it is. A reference to a sheet that the workbook does
      # not have is an error too, although Excel opens such a file: it shows +#REF!+ there, or nothing.
      # Each error names the sheet, row, and column it was found in; see {ValidationError}.
      #
      # @example Group the errors by sheet
      #   workbook = Xlsxrb::Elements::Workbook.new(sheets: [Xlsxrb::Elements::Worksheet.new(name: "A/B")])
      #   workbook.errors.map(&:sheet_index) #=> [0]
      #   workbook.errors.map(&:to_s)        #=> ["Sheet \"A/B\" (index 0): worksheet name cannot contain \\, /, ?, *, [, ], or :"]
      #
      # @return [Array<Elements::ValidationError>] Frozen array of validation errors.
      # @api public
      #: () -> Array[Elements::ValidationError]
      def errors
        explicit = @errors
        return explicit unless explicit.nil?

        self.class.validate(@sheets, workbook_view: @workbook_view, defined_names: @defined_names, workbook_protection: @workbook_protection,
                                     custom_properties: @custom_properties, styles: @styles, workbook_properties: @workbook_properties,
                                     app_properties: @app_properties).freeze
      end

      # Returns whether the workbook is valid according to ECMA-376 and Microsoft Excel limits.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns a one-line summary that names the sheets instead of listing every cell.
      #
      # @return [String]
      #: () -> String
      def inspect
        "#<#{self.class} sheets=#{sheet_names}>"
      end

      EQUALITY_IVARS = VALUE_IVARS.except(:shared_strings).values.freeze
      private_constant :EQUALITY_IVARS

      # Returns true if +other+ is a workbook with equal (`==`) content.
      #
      # The shared strings table is not compared. It is how a file stores the text of its cells,
      # and every cell has its text. A workbook read from a file with a shared strings table equals
      # the same workbook read from a file that keeps the text in the cells, and a built workbook,
      # which has no table, does not differ from the one read from its file because of the table.
      #
      # @example
      #   workbook = Xlsxrb.build { |w| w.sheet("S") { |s| s.row(["a"]) } }
      #   shared = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook)))
      #   inline = Xlsxrb.load(StringIO.new(Xlsxrb.write(workbook, shared_strings: false)))
      #   shared == inline #=> true
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def ==(other)
        return false unless other.instance_of?(self.class)

        EQUALITY_IVARS.all? { |ivar| instance_variable_get(ivar) == other.instance_variable_get(ivar) }
      end

      # Returns true if +other+ is a workbook with `eql?` content. The shared strings table is not
      # compared, as in {#==}.
      #
      # @param other [Object]
      # @return [Boolean]
      # @api public
      #: (untyped other) -> bool
      def eql?(other)
        return false unless other.instance_of?(self.class)

        EQUALITY_IVARS.all? { |ivar| instance_variable_get(ivar).eql?(other.instance_variable_get(ivar)) }
      end

      # Computes a hash code from the class and the content that {#==} compares.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def hash
        [self.class, EQUALITY_IVARS.map { |ivar| instance_variable_get(ivar) }].hash
      end

      # Returns a Hash mapping public workbook attributes to their values,
      # omitting internal transport/diagnostic keys (+:shared_strings+, +:errors+, +:unmapped_data+).
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        super.except(:shared_strings, :errors, :unmapped_data).freeze
      end

      # Returns a Hash of attribute values for keyword pattern matching,
      # computing {#errors} on demand when +:errors+ is requested.
      #
      # @param keys [Array<Symbol>, nil] Optional subset of requested keys, or nil for all keys.
      # @return [Hash{Symbol => Object}]
      # @api public
      #: (Array[Symbol]? keys) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        result = super
        result.key?(:errors) ? result.merge(errors: errors).freeze : result
      end

      # Returns whether the workbook uses the 1904 date system.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date1904?
        workbook_properties.date1904?
      end

      # Returns the internal VBA or application code name of the workbook, or nil if not specified.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def code_name
        workbook_properties.code_name
      end

      # Returns the 0-based active worksheet index from workbookView, or nil if not set.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def active_sheet_index
        workbook_view.active_sheet_index
      end

      # Returns the active worksheet in the workbook, or the first visible worksheet if not set.
      #
      # @return [Elements::Worksheet, nil]
      # @api public
      #: () -> Elements::Worksheet?
      def active_sheet
        index = active_sheet_index
        index ? sheets.at(index) : sheets.find { |sheet| sheet.state == :visible } || sheets.first
      end

      # Returns the 0-based index of the first sheet tab visible in the sheet tab scroll area, or nil if not set.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def first_sheet_index
        workbook_view.first_sheet_index
      end

      # Returns the first sheet tab visible in the sheet tab scroll area, or the first worksheet if not set.
      #
      # @return [Elements::Worksheet, nil]
      # @api public
      #: () -> Elements::Worksheet?
      def first_sheet
        sheets.at(first_sheet_index || 0)
      end

      # Returns whether sheet tabs are displayed in the workbook window.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_sheet_tabs?
        workbook_view.show_sheet_tabs?
      end

      # Returns the ratio between the sheet tabs bar and the horizontal scroll bar (0-1000).
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def tab_ratio
        workbook_view.tab_ratio
      end

      # Returns the workbook calculation properties (<calcPr>).
      #
      # @return [Elements::CalculationProperties]
      # @api public
      attr_reader :calculation_properties #: Elements::CalculationProperties

      # Returns whether Excel is instructed to perform a full recalculation when loading the workbook.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calculation_on_load?
        @calculation_properties.full_calculation_on_load?
      end

      # Returns the defined name matching name (and optionally sheet), or nil.
      #
      # @example
      #   wb.defined_name("SalesTotal")
      #   wb.defined_name("Print_Area", scope: "Sheet1")
      #
      # @param name [String, Symbol] The defined name. One that Excel defines, such as Print_Area, is found
      #   without the prefix `_xlnm.` that a file gives it.
      # @param scope [String, Symbol, Integer, nil] Optional name or 0-based index of the sheet that the name is
      #   local to, or :workbook, as `defined_name` of a builder takes it.
      # @return [Elements::DefinedName, nil]
      # @api public
      #: (String | Symbol name, ?scope: (String | Symbol | Integer)?) -> Elements::DefinedName?
      def defined_name(name, scope: nil)
        sheet_idx = case scope
                    when nil, :workbook then nil
                    when Integer then scope
                    else DslHelpers.sheet_place(sheet_names, scope) || return
                    end

        named = [name.to_s, "_xlnm.#{name}"].lazy.map { |text| defined_names.select { |defined| defined.name.to_s.casecmp?(text) } }.find(&:any?) || EMPTY_ARRAY
        named.find { |defined| defined.local_sheet_id == sheet_idx } || (named.first unless sheet_idx || scope)
      end

      # Returns the worksheet at the given 0-based index or by name.
      #
      # @example
      #   wb.sheet(0)
      #   wb.sheet("Sales")
      #   wb.sheet(:Sales)
      #   wb.sheet(-1) # the last sheet
      #
      # @param identifier [Integer, String, Symbol] 0-based index or sheet name. A negative index counts
      #   from the end among the sheets of the workbook, as a negative index of Array#[] does.
      #   Names are compared as Excel compares them, so "sales" finds the sheet "Sales". Of two sheets
      #   whose names are the same in Excel, each is found by its own.
      # @return [Elements::Worksheet, nil] The sheet, or nil if the workbook has none at the index or of the name.
      # @raise [ArgumentError] If a block is given.
      # @api public
      #: (?Integer | String | Symbol identifier) -> Elements::Worksheet?
      def sheet(identifier = 0)
        DslHelpers.reject_unused_block("Elements::Workbook#sheet", "it returns a sheet that was read, and Xlsxrb.build makes one") if block_given?
        case identifier
        when Integer
          sheets.at(identifier)
        when String, Symbol
          place = DslHelpers.sheet_place(sheet_names, identifier)
          sheets[place] if place
        end
      end
      alias [] sheet

      # Returns all embedded images across all worksheets.
      #
      # @return [Array<Elements::Image>]
      # @api public
      #: () -> Array[Elements::Image]
      def images
        flat_map(&:images).freeze
      end

      # Returns an Array of all worksheet names.
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def sheet_names
        map(&:name).freeze
      end

      # Returns a new Workbook with attributes replaced, clearing stale unmapped/facade metadata.
      #
      # With new +sheets:+, the defined names that are local to a sheet and the active sheet follow
      # their sheets by name, and a sheet with a new name in the place of an old one is the old one
      # renamed. The names that are local to a sheet that is gone are left out, and the names of the
      # print areas and print titles are those of the new sheets. +defined_names:+ and
      # +workbook_view:+ given beside +sheets:+ are taken as they are.
      #
      # A chart, a sparkline, a link, and a formula name their sheet in a text, which stays as it is: after
      # a sheet is renamed or copied they refer to the sheet of the old name. {#rename_sheet} changes them too.
      #
      # A formula keeps the result it was read with when a cell it refers to is changed. Excel calculates
      # the formulas again when it opens the file. Other readers, and {Xlsxrb.load}, give the old result.
      #
      # The style indexes of cells, rows, and columns are those of {#styles}, and the serial numbers of
      # dates count from the first day of the date system of the workbook. A sheet of a workbook
      # with other styles or the other date system is not converted: it raises ArgumentError.
      # Give the sheet the style indexes of this workbook and then its styles with
      # {Elements::Worksheet#with}, or build it from the values of its rows.
      #
      # With new +styles:+, the cells keep the {Elements::Cell#number_format} they were read with, until the
      # workbook is written and loaded again.
      #
      # @param changes [Hash]
      # @return [Elements::Workbook]
      # @api public
      #: (**untyped) -> Elements::Workbook
      def with(**changes)
        return self if changes.empty?

        new_sheets = changes[:sheets]
        # Entries that are no worksheets are held as they are, and reported by errors.
        if [sheets, new_sheets].all? { |list| list.is_a?(Array) && list.all?(Worksheet) }
          check_foreign_sheets(new_sheets)
          places = sheet_places(new_sheets)
          changes = { defined_names: placed_defined_names(new_sheets, places), workbook_view: placed_view(places), **changes }
        end

        # Metadata kept from the file does not outlive the attribute it was read into.
        workbook = super(unmapped_data: unmapped_data.except(*(STALE_UNMAPPED_KEYS & changes.keys)), **changes)
        check_moved_dates(workbook) if workbook.date1904? != date1904?
        workbook
      end

      # Returns a new Workbook in which a sheet has another name, also where the workbook refers to it.
      #
      # The formulas of the cells, tables, data validations, and conditional formats, the defined names, the
      # charts, the sources of the pivot tables, the sparklines, the links to a place in the workbook, and
      # the texts of shapes that show a cell name the sheet by its new name. A chart, a pivot table, or a
      # shape that is written as it was read ({Xlsxrb.load}) has the new name in what its class does not hold too.
      #
      # A text that a formula makes a reference of, as in <tt>INDIRECT("Sales!A1")</tt>, the text of a cell or
      # a comment, the text that a link shows, and a sheet of the same name in another workbook stay as they are.
      # {Elements::Worksheet#with} with +name:+ changes only the name.
      #
      # @example
      #   workbook = Xlsxrb.build do |wb|
      #     wb.sheet("Sales") { |sheet| sheet.row(["Total", 10]) }
      #     wb.sheet("Summary") { |sheet| sheet.row([Xlsxrb.formula("SUM(Sales!B2:B13)")]) }
      #   end
      #   renamed = workbook.rename_sheet("Sales", "Sales 2026")
      #   renamed.sheet("Summary")["A1"].formula_expression # => "SUM('Sales 2026'!B2:B13)"
      #
      # @param sheet [String, Symbol, Integer] The name or the 0-based index of the sheet, as {#sheet} takes them.
      # @param new_name [String, Symbol] The new name.
      # @return [Elements::Workbook] The new workbook, or this one if the sheet has the name already.
      # @raise [ArgumentError] If the workbook has no such sheet, Excel does not take the name, or another
      #   sheet has it. Names are compared as Excel compares them, without regard to case.
      # @api public
      #: (String | Symbol | Integer sheet, String | Symbol new_name) -> Elements::Workbook
      def rename_sheet(sheet, new_name)
        names = sheet_names
        place = sheet.is_a?(Integer) ? (0...names.size).to_a[sheet] : DslHelpers.sheet_place(names, sheet)
        raise ArgumentError, "The workbook has no sheet #{sheet.inspect} to rename; it has #{names.map(&:inspect).join(", ")}" unless place

        name = checked_new_name(new_name, place)
        return self if name == names[place]

        places = Hash.new { |held, given| held[given] = DslHelpers.sheet_place(names, given) } #: Hash[String, Integer?]
        with_sheet_names(place, name) { |given| name if places[given] == place }
      end

      # Validates workbook structure and Excel specification limits across sheets, rows, columns, and cells.
      #
      # @param sheets [Array<Elements::Worksheet>]
      # @param workbook_view [Elements::WorkbookView, nil]
      # @param defined_names [Array<Elements::DefinedName>, nil]
      # @param custom_properties [Hash<String, Elements::CustomProperty>, nil]
      # @return [Array<Elements::ValidationError>] List of errors.
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (untyped sheets, ?workbook_view: Elements::WorkbookView?, ?defined_names: Array[Elements::DefinedName]?, ?workbook_protection: Elements::WorkbookProtection?, ?custom_properties: Hash[String, Elements::CustomProperty]?, ?styles: Elements::Styles?, ?workbook_properties: Elements::WorkbookProperties?, ?app_properties: Elements::AppProperties?) -> Array[Elements::ValidationError]
      def self.validate(sheets, workbook_view: nil, defined_names: nil, workbook_protection: nil, custom_properties: nil, styles: nil, workbook_properties: nil, app_properties: nil)
        Deprecation.warn_internal("Elements::Workbook.validate")

        return [error("sheets must be an Array (got #{sheets.class})")] unless sheets.is_a?(Array)
        return [error("workbook must have at least one sheet")] if sheets.empty?

        others = sheets.grep_v(Worksheet)
        return [error("sheets must hold Worksheet objects only (got #{others.map(&:class).uniq.join(", ")})")] unless others.empty?

        misplaced = sheets.each_with_index.flat_map { |sheet, index| misplaced_parts(sheet, index) }
        return misplaced unless misplaced.empty?

        errs = [] #: Array[Elements::ValidationError]
        errs << error("workbook must have at least one visible sheet") if sheets.none? { |s| s.state == :visible }
        validate_duplicate_sheet_names_into(sheets, errs)
        validate_duplicate_table_names_into(sheets, errs)
        if defined_names
          validate_duplicate_defined_names_into(sheets, defined_names, errs)
          DslHelpers.table_defined_name_collisions(sheets.flat_map(&:tables), defined_names).each { |message| errs << error(message) }
        end
        validate_workbook_view_into(sheets, workbook_view, errs) if workbook_view
        validate_workbook_protection_into(workbook_protection, errs) if workbook_protection
        validate_custom_property_names_into(custom_properties, errs) if custom_properties
        found = ExcelInput.problems do
          ExcelInput.check_book(sheets, defined_names || [], styles)
          ExcelInput.check_properties(workbook_properties, app_properties, custom_properties)
        end
        found.each { |problem| errs << error(problem) }
        DslHelpers.enum_problems(workbook_properties).each { |problem| errs << error("workbook_properties: #{problem}") }
        validate_style_values_into(styles, errs) if styles
        styled = [styles ? styles.cell_formats.size : 0, 1].max
        sheets.each_with_index { |sheet, idx| validate_sheet_into(sheet, idx, errs, styled, workbook_properties&.date1904? || false) }
        validate_sheet_references_into(sheets, defined_names || [], errs)
        errs
      end

      # What refers to a sheet, as Ooxml::SheetReferences names it, in the words of a message.
      REFERRERS = {
        formula: "the formula", data_validation: "a data validation", conditional_format: "a conditional format",
        chart: "a series of a chart", pivot_table: "a pivot table", sparkline: "a sparkline", table: "a formula of a table",
        shape: "the text of a shape", hyperlink: "a link", print_area: "the print area"
      }.freeze
      private_constant :REFERRERS

      class << self
        private

        # Returns an error with +message+ found at +at+, the location keywords of {ValidationError}.
        #: (String message, **untyped at) -> Elements::ValidationError
        def error(message, **at)
          ValidationError.new(message: message, **at)
        end

        # Adds an error for each place that refers to a sheet the workbook does not have (ADR 0066), one if it does so
        # several times. The scope of a defined name is checked with the names.
        #: (Array[Elements::Worksheet] sheets, Array[Elements::DefinedName] defined_names, Array[Elements::ValidationError] errs) -> void
        def validate_sheet_references_into(sheets, defined_names, errs)
          names = sheets.map(&:name)
          there = Hash.new { |held, name| held[name] = !DslHelpers.sheet_place(names, name).nil? }
          found = {} #: Hash[Elements::ValidationError, bool]
          defined_names.each do |defined_name|
            Ooxml::SheetReferences.renamed(defined_name.value.to_s) do |name|
              found[sheet_reference_error("the defined name #{defined_name.name.inspect}", name)] = true unless there[name]
              nil
            end
          end
          sheets.each_with_index do |sheet, index|
            Ooxml::SheetReferences.in_sheet(sheet, names) do |name, what, row, column|
              found[sheet_reference_error(REFERRERS.fetch(what), name, sheet_index: index, sheet_name: sheet.name, row_index: row, column_index: column)] = true unless there[name]
              nil
            end
          end
          errs.concat(found.keys)
        end

        #: (String referrer, String name, **untyped at) -> Elements::ValidationError
        def sheet_reference_error(referrer, name, **at)
          error("#{referrer} refers to the sheet #{name.inspect}, which the workbook does not have", **at)
        end

        # Returns an error for each list of a sheet that holds objects of another class. The other checks
        # ask the parts of a sheet for their attributes, so they need the right ones.
        #: (Elements::Worksheet sheet, Integer index) -> Array[Elements::ValidationError]
        def misplaced_parts(sheet, index)
          at = { sheet_index: index, sheet_name: sheet.name }
          title = sheet.name
          return [error("worksheet name has bytes that are no characters in UTF-8 (got #{title.inspect})", sheet_index: index)] if title.is_a?(String) && !Ooxml::Utils.utf8_text(title).valid_encoding?

          errs = PART_CLASSES.filter_map do |name, class_name|
            klass = Elements.const_get(class_name)
            parts = sheet.public_send(name)
            error(misplaced_message(name, klass, parts), **at) unless !parts.is_a?(Array) || parts.all?(klass)
          end
          rows = sheet.rows
          return errs unless errs.empty? && rows.is_a?(Array)

          row = rows.find { |entry| entry.cells.is_a?(Array) && !entry.cells.all?(Cell) }
          row ? [error(misplaced_message(:cells, Cell, row.cells), **at, row_index: row.index)] : errs
        end

        #: (Symbol name, untyped klass, Array[untyped] parts) -> String
        def misplaced_message(name, klass, parts)
          "#{name} must hold #{klass} objects only (got #{parts.grep_v(klass).map(&:class).uniq.join(", ")})"
        end

        #: (Array[Elements::Worksheet] sheets, Array[Elements::ValidationError] errs) -> void
        def validate_duplicate_sheet_names_into(sheets, errs)
          grouped = {} #: Hash[String, Array[String]]
          sheets.each do |s|
            name = s.name
            next unless name.is_a?(String)

            (grouped[DslHelpers.excel_name_key(name)] ||= []) << name
          end
          dups = grouped.values.select { |group| group.size > 1 }.flatten.uniq
          errs << error("duplicate sheet name: #{dups.map(&:inspect).join(", ")} — sheet names must be unique") unless dups.empty?
        end

        #: (Array[Elements::Worksheet] sheets, Elements::WorkbookView view, Array[Elements::ValidationError] errs) -> void
        def validate_workbook_view_into(sheets, view, errs)
          AttributeTypes.errors(WorkbookView, view.to_h).each { |err| errs << error("workbook_view: #{err}") }
          { active_sheet_index: view.active_sheet_index, first_sheet_index: view.first_sheet_index }.compact.each do |name, index|
            errs << error("#{name} #{index.inspect} is out of bounds (0..#{sheets.size - 1})") unless sheet_at(sheets, index)
          end

          active = sheet_at(sheets, view.active_sheet_index)
          return if active.nil? || active.state == :visible

          errs << error("active_sheet #{active.name.inspect} (index #{view.active_sheet_index}) must be visible (got #{active.state.inspect})")
        end

        # Returns the sheet at +index+, or nil unless it is an Integer inside the sheet list.
        #: (Array[Elements::Worksheet] sheets, untyped index) -> Elements::Worksheet?
        def sheet_at(sheets, index)
          case index
          when Integer then sheets.at(index) unless index.negative?
          end
        end

        #: (Array[Elements::Worksheet] sheets, Array[Elements::ValidationError] errs) -> void
        def validate_duplicate_table_names_into(sheets, errs)
          seen_names = Set.new #: Set[String]
          seen_display_names = Set.new #: Set[String]
          sheets.each do |s|
            s.tables.each do |tbl|
              name = tbl.name
              if name.is_a?(String)
                begin
                  DslHelpers.validate_table_name!(name)
                rescue ArgumentError => e
                  errs << error(e.message)
                end
                errs << error("duplicate table name: #{name.inspect} — table names must be unique") unless seen_names.add?(DslHelpers.excel_name_key(name))
              end
              dname = tbl.display_name
              next unless dname.is_a?(String)

              begin
                DslHelpers.validate_table_name!(dname, context: "table display_name")
              rescue ArgumentError => e
                errs << error(e.message)
              end
              errs << error("duplicate table display name: #{dname.inspect} — table display names must be unique") unless seen_display_names.add?(DslHelpers.excel_name_key(dname))
            end
          end
        end

        #: (Array[Elements::Worksheet] sheets, Array[Elements::DefinedName] defined_names, Array[Elements::ValidationError] errs) -> void
        def validate_duplicate_defined_names_into(sheets, defined_names, errs)
          seen = Set.new #: Set[[String, String | Integer | nil]]
          defined_names.each do |dn|
            name = dn.name
            next unless name.is_a?(String)

            begin
              DslHelpers.validate_defined_name!(name)
            rescue ArgumentError => e
              errs << error(e.message)
            end

            sheet_id = dn.local_sheet_id
            sheet_name = dn.local_sheet_name
            # Only an Integer inside the sheet list names a sheet; any other id (a String, a negative or
            # fractional number) is reported and becomes its own scope rather than borrowing a sheet's.
            scope_sheet = sheet_at(sheets, sheet_id)
            if !sheet_id.nil? && scope_sheet.nil?
              errs << error("defined name #{name.inspect} references out-of-bounds local_sheet_id #{sheet_id.inspect}")
            elsif sheet_id.nil? && !sheet_name.nil? && sheets.none? { |s| DslHelpers.excel_name_key(s.name) == DslHelpers.excel_name_key(sheet_name) }
              errs << error("defined name #{name.inspect} references unknown scope sheet #{sheet_name.inspect}")
            end
            scope = scope_sheet ? scope_sheet.name : sheet_id || sheet_name
            scope_key = scope.is_a?(String) ? DslHelpers.excel_name_key(scope) : scope
            next if seen.add?([DslHelpers.excel_name_key(name), scope_key])

            errs << error("duplicate defined name: #{name.inspect}#{" in scope #{scope.inspect}" if scope}")
          end
        end

        #: (Hash[String, Elements::CustomProperty] custom_properties, Array[Elements::ValidationError] errs) -> void
        def validate_custom_property_names_into(custom_properties, errs)
          DslHelpers.custom_property_name_clashes(custom_properties.keys).each do |names|
            errs << error("custom property names differ only by letter case: #{names.map(&:inspect).join(", ")}")
          end
        end

        #: (Elements::Worksheet sheet, Integer idx, Array[Elements::ValidationError] errs, Integer styled, bool date1904) -> void
        def validate_sheet_into(sheet, idx, errs, styled, date1904)
          at = { sheet_index: idx, sheet_name: sheet.name }
          sheet.errors.each { |err| errs << err.with(**at) }
          errs << error("invalid sheet state #{sheet.state.inspect} — allowed states are :visible, :hidden, :very_hidden", **at) unless VALID_SHEET_STATES.include?(sheet.state)
          merge_index = DslHelpers::MergeRangeIndex.new
          sheet.merged_cells.each do |range|
            unless range.is_a?(String) && range.match?(MERGE_RANGE_PATTERN)
              errs << error("invalid merge range format: #{range.inspect}", **at)
              next
            end
            bounds = DslHelpers.parse_merge_bounds(range)
            if bounds.nil?
              errs << error("invalid merge range bounds: #{range.inspect}", **at)
              next
            end
            if (prev_ref = merge_index.find_overlap(bounds))
              errs << error("overlapping merged cell ranges: #{prev_ref.inspect} and #{range.inspect}", **at)
            else
              merge_index.add(range, bounds)
            end
          end
          validate_sheet_settings_into(sheet, at, errs)
          validate_sheet_refs_into(sheet, at, errs, merge_index: merge_index)
          validate_sheet_drawing_anchors_into(sheet, at, errs)
          validate_sheet_columns_into(sheet.columns, at, errs, styled)
          validate_sheet_rows_into(sheet.rows, at, errs, styled, date1904)
          ExcelInput.problems { ExcelInput.check_sheet(sheet) }.each { |problem| errs << error(problem, **at) }
        end

        # Reports the sheet settings whose values do not match their declared types; see {AttributeTypes}.
        #: (Elements::Worksheet sheet, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_sheet_settings_into(sheet, at, errs)
          SHEET_SETTINGS.each do |name|
            next unless (record = sheet.public_send(name))

            AttributeTypes.errors(record.class, record.to_h).each { |err| errs << error("#{name}: #{err}", **at) }
          end
          SHEET_PARTS.each do |name, label|
            DslHelpers.enum_problems(sheet.public_send(name)).each { |problem| errs << error("#{label}: #{problem}", **at) }
          end
          TYPED_PARTS.each do |name, method|
            [*sheet.public_send(name)].each { |part| DslHelpers.option_type_problems(method, part.to_h).each { |problem| errs << error(problem, **at) } }
          end
          sheet.tables.each do |table|
            errs << error("table #{table.name.inspect} has no ref", **at) if table.ref.nil?
            errs << error("table #{table.name.inspect} has no columns", **at) if table.columns.empty?
          end
          sheet.comments.each { |comment| errs << error("a comment has no ref", **at) if comment.ref.nil? }
          sheet.images.each { |image| errs << error("an image has no data", **at) unless image.data.is_a?(String) || (image.data.nil? && image.unmapped_data[:link]) }
          sheet.hyperlinks.each { |link| DslHelpers.option_type_problems(:hyperlink, link.to_h).each { |problem| errs << error(problem, **at) } }
          sheet.charts.each { |chart| DslHelpers.chart_type_problems(chart).each { |problem| errs << error(problem, **at) } }
        end

        #: (Elements::WorkbookProtection protection, Array[Elements::ValidationError] errs) -> void
        def validate_workbook_protection_into(protection, errs)
          %i[legacy_password_hash legacy_revisions_password_hash].each do |attr|
            case value = protection.public_send(attr)
            when nil, DslHelpers::LEGACY_PASSWORD_HASH_PATTERN then nil
            else errs << error("workbook_protection #{attr} must be a 4-character hexadecimal string (got #{value.inspect})")
            end
          end
        end

        #: (Elements::Worksheet sheet, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs, merge_index: DslHelpers::MergeRangeIndex) -> void
        def validate_sheet_refs_into(sheet, at, errs, merge_index:)
          if (sp_hash = sheet.sheet_protection&.legacy_password_hash) && !sp_hash.match?(DslHelpers::LEGACY_PASSWORD_HASH_PATTERN)
            errs << error("sheet_protection legacy_password_hash must be a 4-character hexadecimal string (got #{sp_hash.inspect})", **at)
          end
          sheet.protected_ranges.each do |pr|
            pr_hash = pr.legacy_password_hash
            next if pr_hash.nil? || pr_hash.match?(DslHelpers::LEGACY_PASSWORD_HASH_PATTERN)

            errs << error("protected_range legacy_password_hash must be a 4-character hexadecimal string (got #{pr_hash.inspect})", **at)
          end
          sheet.hyperlinks.each do |link|
            DslHelpers.validate_cell_range!(link.ref, context: "hyperlink")
          rescue ArgumentError => e
            errs << error(e.message, **at)
          end
          table_index = DslHelpers::MergeRangeIndex.new
          sheet.tables.each do |tbl|
            ref = tbl.ref
            cols = tbl.columns
            unless ref.nil?
              begin
                DslHelpers.validate_cell_range!(ref, context: "table")
                DslHelpers.validate_table_column_count!(ref, cols) unless cols.empty?
              rescue ArgumentError => e
                errs << error(e.message, **at)
              end
              if (bounds = DslHelpers.parse_merge_bounds(ref))
                if (prev_tbl = table_index.find_overlap(bounds))
                  errs << error("overlapping table ranges: #{prev_tbl.inspect} and #{ref.inspect}", **at)
                else
                  table_index.add(ref, bounds)
                end
                if (hit_merge = merge_index.find_overlap(bounds))
                  errs << error("table range #{ref.inspect} overlaps merged cell range #{hit_merge.inspect}", **at)
                end
              end
            end

            begin
              DslHelpers.validate_table_columns!(cols)
            rescue ArgumentError => e
              errs << error(e.message, **at)
            end
          end
          validate_optional_ref_into(sheet.auto_filter&.ref, :range, "auto_filter", at, errs)
          validate_optional_ref_into(sheet.print_area, :print_area, "print_area", at, errs)
          columns = sheet.filter_columns.keys
          bounds = DslHelpers.parse_merge_bounds(sheet.auto_filter&.ref.to_s)
          if sheet.auto_filter.nil?
            errs << error("filter_columns are given without an auto_filter, and are not written", **at) if columns.any?
          elsif bounds
            columns.each { |column| errs << error("filter_columns #{column} is beside the auto_filter #{sheet.auto_filter.ref}, and filters nothing", **at) if column.is_a?(Integer) && column > bounds[3] - bounds[1] }
          end
          { freeze_pane: %i[row column], split_pane: %i[y_split x_split] }.each do |name, sizes|
            pane = sheet.public_send(name).to_h
            sizes.each do |size|
              errs << error("#{name} #{size} must be a number of 0 or more (got #{pane[size].inspect})", **at) unless pane[size].nil? || (pane[size].is_a?(Numeric) && !pane[size].negative?)
            end
          end
          validate_optional_ref_into(sheet.freeze_pane&.top_left_cell, :cell, "freeze_pane top_left_cell", at, errs)
          validate_optional_ref_into(sheet.split_pane&.top_left_cell, :cell, "split_pane top_left_cell", at, errs)
          sheet.selections.each do |sel|
            validate_optional_ref_into(sel.active_cell, :cell, "selection active_cell", at, errs)
            validate_optional_ref_into(sel.sqref, :sqref, "selection sqref", at, errs)
          end
          sheet.comments.each { |cm| validate_optional_ref_into(cm.ref, :cell, "comment", at, errs) }
          if sheet.sort_state
            begin
              DslHelpers.validate_sort_state_refs!(sheet.sort_state.ref, sheet.sort_state.conditions)
            rescue ArgumentError => e
              errs << error(e.message, **at)
            end
          end
          sheet.data_validations.each { |dv| validate_optional_ref_into(dv.sqref, :sqref, "data_validation", at, errs) }
          # The rules of one element have the same ranges, which can be many.
          problems = Hash.new do |checked, sqref|
            validate_optional_ref_into(sqref, :sqref, "conditional_format", at, found = []) #: untyped
            checked[sqref] = found
          end
          sheet.conditional_formats.each { |cf| errs.concat(problems[cf.sqref]) }
          sheet.protected_ranges.each { |pr| validate_optional_ref_into(pr.sqref, :sqref, "protected_range", at, errs) }
          sheet.ignored_errors.each { |ie| validate_optional_ref_into(ie.sqref, :sqref, "ignored_error", at, errs) }
          sheet.cell_watches.each { |cw| validate_optional_ref_into(cw, :cell, "cell_watch", at, errs) }
          sheet.sparkline_groups.each do |sg|
            DslHelpers.validate_sparkline_refs!(sg.sparklines)
          rescue ArgumentError => e
            errs << error(e.message, **at)
          end
        end

        #: (untyped value, Symbol kind, String context, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_optional_ref_into(value, kind, context, at, errs)
          return if value.nil?

          case kind
          when :cell then DslHelpers.validate_cell_ref!(value, context: context)
          when :range then DslHelpers.validate_cell_range!(value, context: context)
          when :sqref then DslHelpers.validate_sqref!(value, context: context)
          when :print_area then DslHelpers.validate_print_area!(value, context: context)
          end
        rescue ArgumentError => e
          errs << error(e.message, **at)
        end

        #: (Elements::Worksheet sheet, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_sheet_drawing_anchors_into(sheet, at, errs)
          { "image" => sheet.images, "shape" => sheet.shapes, "chart" => sheet.charts, "comment" => sheet.comments }.each do |label, items|
            items.each do |item|
              validate_drawing_size_into(label, item, at, errs) unless label == "comment"
              next if item.from_column.nil? && item.from_row.nil? && item.to_column.nil? && item.to_row.nil?

              begin
                DslHelpers.validate_drawing_anchor!(
                  from_column: item.from_column || 0, from_row: item.from_row || 0,
                  to_column: item.to_column, to_row: item.to_row,
                  from_column_offset: item.from_column_offset, from_row_offset: item.from_row_offset,
                  to_column_offset: item.to_column_offset, to_row_offset: item.to_row_offset,
                  context: label
                )
              rescue ArgumentError => e
                errs << error(e.message, **at)
              end
            end
          end
        end

        #: (String label, untyped item, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_drawing_size_into(label, item, at, errs)
          rotation = item.to_h[:rotation] unless label == "chart"
          if !rotation.nil? && !AttributeTypes.number?(rotation)
            errs << error("#{label} rotation: takes a finite number, got #{rotation.inspect}", **at)
          elsif rotation && !DslHelpers.stored_angle?(rotation)
            errs << error("#{label} rotation: takes degrees that fit in 32 bits of 60,000ths, got #{rotation}", **at)
          end
          %i[width_emu height_emu].each do |name|
            DslHelpers.drawing_size!(label.to_sym, name, item.public_send(name))
          rescue ArgumentError => e
            errs << error(e.message, **at)
          end
        end

        #: (Array[Elements::Column] columns, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs, Integer styled) -> void
        def validate_sheet_columns_into(columns, at, errs, styled)
          columns.each do |col|
            at_column = at.merge(column_index: col.index)
            col.errors.each { |err| errs << err.with(**at_column) }
            # A column that Excel shows with its largest width, 255, has a part of a character for its margins as well.
            w = col.width
            errs << error("width #{w.inspect} must be between 0 and 256 characters", **at_column) unless w.nil? || (0..256).cover?(w)
            last = col.end_index
            errs << error("end_index #{last} is before the index of the column, #{col.index}", **at_column) if last.is_a?(Integer) && col.index.is_a?(Integer) && last < col.index
            validate_outline_level_into(col.outline_level, at_column, errs)
            validate_style_index_into(col.style_index, styled, at_column, errs)
          end
        end

        # Reports an outline level of a row or column that is not an Integer from 0 to 7.
        #: (untyped level, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_outline_level_into(level, at, errs)
          return if level.nil? || AttributeTypes.match?(AttributeTypes::OUTLINE_LEVEL, level)

          errs << error("outline_level #{level.inspect} must be an Integer between 0 and 7", **at)
        end

        #: (untyped rows, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs, Integer styled, bool date1904) -> void
        def validate_sheet_rows_into(rows, at, errs, styled, date1904)
          case rows
          when Array
            last = -1
            shared = {} #: Hash[untyped, bool]
            # A file can use one long rich text in every cell, so each text is checked once.
            rich_texts = {}.compare_by_identity #: Hash[Elements::RichText, Array[String]]
            rows.each do |row|
              at_row = at.merge(row_index: row.index)
              if row.index.is_a?(Integer)
                errs << error("rows must be in the order of their index, and this one is after row #{last}", **at_row) if row.index < last
                last = row.index
              end
              row.errors.each { |err| errs << err.with(**at_row) }
              height = row.height
              errs << error("height #{height.inspect} must be between 0 and 409.5 points", **at_row) unless height.nil? || (0..409.5).cover?(height)
              validate_outline_level_into(row.outline_level, at_row, errs)
              validate_style_index_into(row.style_index, styled, at_row, errs)
              case cells = row.cells
              when Array
                validate_cell_places_into(row.index, cells, at_row, errs)
                cells.each do |cell|
                  validate_cell_into(cell, at_row, errs, styled, shared, rich_texts)
                  problem = date_problem(cell._given_date || cell.value, date1904)
                  errs << error(problem, **at_row, column_index: cell.column_index) if problem
                end
              end
            end
          end
        end

        # Returns why no file holds +value+, a date before or after those of the date system, or nil.
        #: (untyped value, bool date1904) -> String?
        def date_problem(value, date1904)
          case value
          when String, Numeric, nil then nil
          when Date, Time
            Ooxml::Utils.date_to_serial(value.is_a?(Time) ? Date.new(value.year, value.month, value.day) : value, date1904: date1904)
            nil
          end
        rescue ArgumentError => e
          e.message
        end

        # Reports the first cell of a row that names another row, and the first that is not after the one
        # before it. Excel does not open a file with either.
        #: (untyped index, Array[Elements::Cell] cells, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_cell_places_into(index, cells, at, errs)
          astray = nil #: Elements::Cell?
          pair = nil #: Array[untyped]?
          last = -1 #: untyped
          cells.each do |cell|
            astray ||= cell if cell.row_index != index
            column = cell.column_index
            # A cell without the number of a column is reported by itself.
            break last = nil unless column.is_a?(Integer)

            pair ||= [last, column] if column <= last && last >= 0
            last = column
          end
          astray ||= cells.find { |cell| cell.row_index != index } if last.nil?
          errs << error("the cell is in another row, #{astray.row_index.inspect}", **at, column_index: astray.column_index) if astray
          errs << error("the cells of a row must be in the order of their columns, one for each, and this one is after column #{pair[0]}", **at, column_index: pair[1]) if pair && last
        end

        # Reports the fonts, fills, borders, and alignments whose enumeration values no style has, and the
        # cell formats that name a font, fill, or border the workbook does not have.
        #: (Elements::Styles styles, Array[Elements::ValidationError] errs) -> void
        def validate_style_values_into(styles, errs)
          STYLE_PARTS.each do |name, label|
            DslHelpers.enum_problems(styles.public_send(name)).each { |problem| errs << error("#{label}: #{problem}") }
          end
          FORMAT_PARTS.each do |attr, (name, written)|
            last = [styles.public_send(name).size, written].max - 1
            styles.cell_formats.each_with_index do |format, index|
              id = format.public_send(attr)
              errs << error("cell format #{index}: #{attr} #{id} is not in the #{name} of the workbook (0..#{last})") if id.is_a?(Integer) && !id.between?(0, last)
            end
          end
        end

        # Reports an index of a style that the workbook does not have.
        #: (untyped index, Integer styled, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs) -> void
        def validate_style_index_into(index, styled, at, errs)
          errs << error("style_index #{index} is not in the styles of the workbook (0..#{styled - 1})", **at) if index.is_a?(Integer) && !index.between?(0, styled - 1)
        end

        #: (Elements::Cell cell, Hash[Symbol, untyped] at, Array[Elements::ValidationError] errs, Integer styled, Hash[untyped, bool] shared, Hash[Elements::RichText, Array[String]] rich_texts) -> void
        def validate_cell_into(cell, at, errs, styled, shared, rich_texts)
          # Cells read from a file are created without validation.
          cell_errors = cell.errors.empty? ? Cell.validate(cell.row_index, cell.column_index, cell.value) : cell.errors
          value = cell.value
          formula = cell.formula || value
          style = cell.style_index
          return if cell_errors.empty? && !formula.is_a?(Formula) && !value.is_a?(RichText) && (style.nil? || (style.is_a?(Integer) && style.between?(0, styled - 1)))

          at = at.merge(column_index: cell.column_index)
          cell_errors.each { |err| errs << err.with(**at) }
          validate_style_index_into(style, styled, at, errs)
          (rich_texts[value] ||= DslHelpers.enum_problems(value)).each { |problem| errs << error(problem, **at) } if value.is_a?(RichText)
          ExcelInput.problems { ExcelInput.check_rich_text(value, cell.ref.to_s) }.each { |problem| errs << error(problem, **at) } if value.is_a?(RichText)
          case formula
          when Formula
            ExcelInput.problems { ExcelInput.check_formula(formula, shared, [cell.row_index, cell.column_index]) }.each { |problem| errs << error(problem, **at) }
            validate_optional_ref_into(formula.ref, :range, "formula ref", at, errs)
            validate_optional_ref_into(formula.data_table_ref1, :cell, "formula data_table_ref1", at, errs)
            validate_optional_ref_into(formula.data_table_ref2, :cell, "formula data_table_ref2", at, errs)
          end
        end
      end

      private

      # Returns the name for the sheet at +place+ as a text, or raises for one that Excel does not take there.
      #: (untyped new_name, Integer place) -> String
      def checked_new_name(new_name, place)
        name = Ooxml::Utils.utf8_text(new_name.to_s).dup.freeze
        error = Worksheet.validate(name, []).first
        raise ArgumentError, "The new name of a sheet is not one that Excel takes: #{error.message}" if error

        key = DslHelpers.excel_name_key(name)
        held = sheet_names.each_with_index.find { |other, index| index != place && other && DslHelpers.excel_name_key(other) == key }
        raise ArgumentError, "The workbook has another sheet with the name #{held[0].inspect}, which is #{name.inspect} for Excel" if held

        name
      end

      # Returns the workbook with +name+ for the sheet at +place+. The block returns it for the names in the
      # references that stand for that sheet, and nil for the others.
      #: (Integer place, String name) { (String, ?Symbol, ?Integer?, ?Integer?) -> String? } -> Elements::Workbook
      def with_sheet_names(place, name, &)
        names = sheet_names
        renaming = Ooxml::KeptParts::Renaming.new(&)
        new_sheets = sheets.each_with_index.map do |sheet, index|
          changed = renaming.sheet(sheet, Ooxml::SheetReferences.in_sheet(sheet, names, &))
          index == place ? changed.with(name: name) : changed
        end
        changes = { sheets: new_sheets, defined_names: Ooxml::SheetReferences.in_defined_names(defined_names, &) }
        titles = app_properties&.titles_of_parts || EMPTY_ARRAY
        changes[:app_properties] = app_properties.with(titles_of_parts: Ooxml::SheetReferences.in_titles(titles, &)) unless titles.empty?
        workbook = with(**changes)
        kept = Ooxml::KeptParts.of(self)
        kept ? Ooxml::KeptParts.keep(workbook, kept.renamed(self, workbook)) : workbook
      end

      # Returns +value+ as an instance of the value object class +klass+, building it from a Hash.
      #: (Class klass, untyped value) -> untyped
      def record(klass, value)
        case value
        when klass then value
        else klass.new(**DslHelpers.hashed_protection(klass, value))
        end
      end

      # Returns the custom properties given as a Hash of name => property or value, or as an Array.
      #: (untyped entries) -> Array[Elements::CustomProperty]?
      def custom_property_list(entries)
        case entries
        when Hash
          entries.map do |name, entry|
            case entry
            when CustomProperty then entry
            when Hash then custom_property(name, entry)
            else CustomProperty.new(name: name.to_s, value: entry)
            end
          end
        when Array
          entries.map do |entry|
            case entry
            when Hash then custom_property(nil, entry)
            when CustomProperty then entry
            else
              problem = "custom_properties must hold Elements::CustomProperty or Hash values (got #{entry.inspect})"
              # An object with a name was taken until it is written.
              raise ArgumentError, problem unless entry.respond_to?(:name)

              DslHelpers.warn_rejected_value(problem)
              entry
            end
          end
        end
      end

      # Returns the defined name with the index and the name of the sheet that it is local to, if the workbook has
      # that sheet. The index says which it is if there are both.
      #: (Elements::DefinedName defined_name) -> Elements::DefinedName
      def in_named_sheet(defined_name)
        index = defined_name.local_sheet_id
        index = sheets.index { |held| held.name.to_s.casecmp?(defined_name.local_sheet_name.to_s) } if index.nil? && defined_name.local_sheet_name
        sheet = sheets.at(index) if index.is_a?(Integer) && !index.negative?
        return defined_name if sheet.nil? || (index == defined_name.local_sheet_id && sheet.name == defined_name.local_sheet_name)

        defined_name.with(local_sheet_id: index, local_sheet_name: sheet.name)
      end

      # Builds a custom property from a Hash with Symbol or String keys.
      #: (untyped name, Hash[untyped, untyped] entry) -> Elements::CustomProperty
      def custom_property(name, entry)
        fields = entry.transform_keys(&:to_sym)
        type = case given = fields[:type]
               when String then given.to_sym
               else given
               end
        CustomProperty.new(name: (fields[:name] || name).to_s, value: fields[:value], type: type, link_target: fields[:link_target])
      end

      # Rejects +new_sheets+ whose cells look different in this workbook, as they come from
      # one with other styles or the other date system.
      #: (Array[Elements::Worksheet] new_sheets) -> void
      def check_foreign_sheets(new_sheets)
        new_sheets.each do |sheet|
          next if sheets.any? { |held| held.equal?(sheet) }

          if foreign_styles?(sheet)
            raise ArgumentError, "The sheet #{sheet.name.inspect} given to Elements::Workbook#with has the style indexes of another workbook, which are other styles in this one; give it those of this workbook, and then its styles, with Elements::Worksheet#with"
          elsif sheet.date1904? != date1904? && sheets.all? { |held| held.date1904? != sheet.date1904? } && sheet.rows.any? { |row| row.cells.any? { |cell| dated?(cell) } }
            raise ArgumentError, "The sheet #{sheet.name.inspect} given to Elements::Workbook#with has dates of the #{sheet.date1904? ? 1904 : 1900} date system, which are other dates in this workbook; build it from the values of its rows"
          end
        end
      end

      # Returns whether a cell has a date that counts from the first day of its date system, and not one that it
      # was given, which is written in the date system of the workbook.
      #: (Elements::Cell cell) -> bool
      def dated?(cell)
        cell.date_format? && cell._given_date.nil?
      end

      # Rejects the sheets of +workbook+, which has the other date system than this one, whose dates
      # count from the first day of this one.
      #: (Elements::Workbook workbook) -> void
      def check_moved_dates(workbook)
        moved = workbook.sheets.grep(Worksheet).select { |sheet| sheet.date1904? == date1904? && sheet.rows.any? { |row| row.cells.any? { |cell| dated?(cell) } } }
        return if moved.empty?

        raise ArgumentError, "date1904: #{workbook.date1904?} given to Elements::Workbook#with moves the dates in the cells of #{moved.map { |sheet| sheet.name.inspect }.join(", ")} by 1,462 days; build the workbook from the values of its rows"
      end

      # Returns whether a sheet uses styles that are neither those of the workbook nor of a sheet in it.
      #: (Elements::Worksheet sheet) -> bool
      def foreign_styles?(sheet)
        given = sheet.styles
        return false if given.nil? || [styles, *sheets.map(&:styles)].any? { |held| held.equal?(given) }
        return false if [styles, *sheets.map(&:styles).uniq(&:object_id)].include?(given)

        used = ->(item) { item.style_index.to_i.positive? }
        sheet.columns.any?(&used) || sheet.rows.any? { |row| used.call(row) || row.cells.any?(&used) }
      end

      # Returns the index of each sheet of the workbook among +new_sheets+, or nil for one that is gone.
      #: (Array[untyped] new_sheets) -> Array[Integer?]
      def sheet_places(new_sheets)
        old_names = sheet_names
        new_names = new_sheets.map(&:name)
        old_names.each_with_index.map do |name, index|
          new_names.index(name) || (index if index < new_names.size && !old_names.include?(new_names[index]))
        end
      end

      # Returns the workbook view with the numbers of the sheets that it names at their new places.
      #: (Array[Integer?] places) -> Elements::WorkbookView
      def placed_view(places)
        numbers = { active_sheet_index: active_sheet_index, first_sheet_index: first_sheet_index }
        held = numbers.select { |_, index| index.is_a?(Integer) && index.between?(0, places.size - 1) }
        workbook_view.with(**held.transform_values { |index| places[index] })
      end

      # Returns the defined names with the local ones at the new places of their sheets, and with the names
      # of the print areas and print titles that +new_sheets+ have.
      #: (Array[untyped] new_sheets, Array[Integer?] places) -> Array[Elements::DefinedName]
      def placed_defined_names(new_sheets, places)
        names = defined_names.filter_map do |entry|
          index = entry.local_sheet_id
          next entry unless index.is_a?(Integer) && index.between?(0, places.size - 1)

          place = places[index]
          entry.with(local_sheet_id: place) if place
        end
        new_sheets.each_with_index { |sheet, index| place_print_names(names, sheet, index, places.index(index)&.then { |old| sheets[old] }) }
        names
      end

      # Replaces the names of the print area and the print titles of +new_ws+ in +names+ if they are not those of +old_ws+.
      #: (Array[Elements::DefinedName] names, untyped new_ws, Integer idx, Elements::Worksheet? old_ws) -> void
      def place_print_names(names, new_ws, idx, old_ws)
        new_name = new_ws.name || "Sheet#{idx + 1}"
        old_name = old_ws&.name
        renamed = !old_ws.nil? && new_name != old_name

        if new_ws.print_area != old_ws&.print_area || (renamed && !new_ws.print_area.nil?)
          names.reject! { |dn| matches_sheet_print_dn?(dn, "_xlnm.Print_Area", idx, old_name, new_name) }
          names << Elements::DefinedName.new(name: "_xlnm.Print_Area", value: DslHelpers.print_area_formula(new_name, new_ws.print_area), local_sheet_id: idx) if new_ws.print_area
        end
        return unless new_ws.print_titles != old_ws&.print_titles || (renamed && !new_ws.print_titles.nil?)

        names.reject! { |dn| matches_sheet_print_dn?(dn, "_xlnm.Print_Titles", idx, old_name, new_name) }
        return unless new_ws.print_titles

        formula = DslHelpers.print_titles_formula(new_name, new_ws.print_titles.rows, new_ws.print_titles.columns)
        names << Elements::DefinedName.new(name: "_xlnm.Print_Titles", value: formula, local_sheet_id: idx) unless formula.empty?
      end

      #: (Elements::DefinedName defined_name_entry, String target_name, Integer idx, String? old_name, String new_name) -> bool
      def matches_sheet_print_dn?(defined_name_entry, target_name, idx, old_name, new_name)
        return false unless defined_name_entry.name == target_name
        return defined_name_entry.local_sheet_id == idx unless defined_name_entry.local_sheet_id.nil?
        return true if defined_name_entry.local_sheet_name && [old_name, new_name].include?(defined_name_entry.local_sheet_name)
        return false unless defined_name_entry.value

        [old_name, new_name].compact.uniq.any? do |sname|
          defined_name_entry.value.start_with?("#{DslHelpers.quote_sheet_name(sname)}!", "#{sname}!")
        end
      end
    end
  end
end
