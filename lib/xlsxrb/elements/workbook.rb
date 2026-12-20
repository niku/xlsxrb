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

      value_attributes :sheets, :shared_strings, :styles, :unmapped_data, :errors, :defined_names, :workbook_properties, :workbook_view, :calc_properties, :core_properties, :app_properties, :workbook_protection, :custom_properties

      # Worksheets in this workbook.
      attr_reader :sheets #: Array[Elements::Worksheet]
      # Shared strings table entries.
      attr_reader :shared_strings #: Array[String]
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
      # Workbook calculation properties (<calcPr>).
      attr_reader :calc_properties #: Elements::CalcProperties
      # Dublin Core document properties (docProps/core.xml).
      attr_reader :core_properties #: Elements::CoreProperties
      # Application document properties (docProps/app.xml).
      attr_reader :app_properties #: Elements::AppProperties
      # Workbook protection settings (<workbookProtection>), or nil.
      attr_reader :workbook_protection #: Elements::WorkbookProtection?
      # User-defined custom document properties keyed by property name.
      attr_reader :custom_properties #: Hash[String, Elements::CustomProperty]

      STALE_UNMAPPED_KEYS = %i[
        defined_names workbook_properties workbook_view calc_properties core_properties app_properties workbook_protection custom_properties
      ].freeze
      VALID_SHEET_STATES = %i[visible hidden very_hidden].freeze
      MERGE_RANGE_PATTERN = /\A[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?\z/
      private_constant :STALE_UNMAPPED_KEYS, :VALID_SHEET_STATES, :MERGE_RANGE_PATTERN

      # @param sheets [Array<Elements::Worksheet>] Worksheets in the workbook.
      # @param shared_strings [Array<String>] Shared strings table.
      # @param styles [Elements::Styles, Hash] Styles definition.
      # @param unmapped_data [Hash] Additional metadata for round-tripping.
      # @param errors [Array<String>, nil] Validation errors.
      # @param defined_names [Array<Hash>, nil] Defined names list.
      # @param workbook_properties [Elements::WorkbookProperties, Hash, nil] Workbook properties.
      # @param workbook_view [Elements::WorkbookView, Hash, nil] Workbook view settings.
      # @param calc_properties [Elements::CalcProperties, Hash, nil] Workbook calculation properties.
      # @param core_properties [Elements::CoreProperties, Hash, nil] Core properties.
      # @param app_properties [Elements::AppProperties, Hash, nil] App properties.
      # @param workbook_protection [Elements::WorkbookProtection, Hash, nil] Workbook protection.
      # @param custom_properties [Hash, Array, nil] Custom properties.
      # @param date1904 [Boolean] Whether the workbook uses the 1904 date system.
      #: (?sheets: Array[Elements::Worksheet], ?shared_strings: Array[String], ?styles: Elements::Styles | Hash[untyped, untyped], ?unmapped_data: Hash[untyped, untyped], ?errors: Array[String]?, ?defined_names: Array[untyped]?, ?workbook_properties: (Elements::WorkbookProperties | Hash[Symbol, untyped])?, ?workbook_view: (Elements::WorkbookView | Hash[Symbol, untyped])?, ?calc_properties: (Elements::CalcProperties | Hash[Symbol, untyped])?, ?core_properties: (Elements::CoreProperties | Hash[Symbol, untyped])?, ?app_properties: (Elements::AppProperties | Hash[Symbol, untyped])?, ?workbook_protection: (Elements::WorkbookProtection | Hash[Symbol, untyped])?, ?custom_properties: (Hash[String, Elements::CustomProperty] | Hash[untyped, untyped] | Array[untyped])?, ?date1904: bool) -> void
      def initialize(sheets: [], shared_strings: [], styles: {}, unmapped_data: {}, errors: nil, defined_names: nil,
                     workbook_properties: nil, workbook_view: nil, calc_properties: nil,
                     core_properties: nil, app_properties: nil, workbook_protection: nil,
                     custom_properties: nil, date1904: false)
        dns = (defined_names || unmapped_data[:defined_names] || unmapped_data.dig(:facade, :defined_names) || []).map do |dn|
          dn.is_a?(Elements::DefinedName) ? dn : Elements::DefinedName.new(**dn)
        end
        unmapped = unmapped_data

        raw_wb_props = workbook_properties || unmapped[:workbook_properties] || unmapped.dig(:facade, :workbook_properties) || {}
        norm_wb_props = raw_wb_props.is_a?(Elements::WorkbookProperties) ? raw_wb_props : Elements::WorkbookProperties.new(**raw_wb_props)
        if date1904 && !norm_wb_props.date1904?
          norm_wb_props = norm_wb_props.with(date1904: true)
          unmapped = unmapped.dup
          unmapped[:workbook_properties] = (unmapped[:workbook_properties] || {}).merge(date1904: true)
        end

        raw_wb_view = workbook_view || unmapped[:workbook_view] || unmapped.dig(:facade, :workbook_view) || {}
        norm_wb_view = raw_wb_view.is_a?(Elements::WorkbookView) ? raw_wb_view : Elements::WorkbookView.new(**raw_wb_view)

        raw_calc_props = calc_properties || unmapped[:calc_properties] || unmapped.dig(:facade, :calc_properties) || {}
        norm_calc_props = raw_calc_props.is_a?(Elements::CalcProperties) ? raw_calc_props : Elements::CalcProperties.new(**raw_calc_props)

        raw_core = core_properties || unmapped[:core_properties] || unmapped.dig(:facade, :core_properties) || {}
        norm_core = raw_core.is_a?(Elements::CoreProperties) ? raw_core : Elements::CoreProperties.new(**raw_core)

        raw_app = app_properties || unmapped[:app_properties] || unmapped.dig(:facade, :app_properties) || {}
        norm_app = raw_app.is_a?(Elements::AppProperties) ? raw_app : Elements::AppProperties.new(**raw_app)

        raw_prot = workbook_protection || unmapped[:workbook_protection] || unmapped.dig(:facade, :workbook_protection)
        norm_prot = if raw_prot.nil?
                      nil
                    elsif raw_prot.is_a?(Elements::WorkbookProtection)
                      raw_prot
                    else
                      Elements::WorkbookProtection.new(**raw_prot)
                    end

        raw_custom = custom_properties || unmapped[:custom_properties] || unmapped.dig(:facade, :custom_properties) || {}
        norm_custom = if raw_custom.is_a?(Hash)
                        raw_custom.map do |k, v|
                          if v.is_a?(Elements::CustomProperty)
                            v
                          elsif v.is_a?(Hash)
                            Elements::CustomProperty.new(name: (v[:name] || v["name"] || k).to_s, value: v.key?(:value) ? v[:value] : v["value"], type: v[:type] || v["type"], link_target: v[:link_target] || v["link_target"])
                          else
                            Elements::CustomProperty.new(name: k.to_s, value: v)
                          end
                        end
                      elsif raw_custom.is_a?(Array)
                        raw_custom.map do |v|
                          if v.is_a?(Hash)
                            Elements::CustomProperty.new(name: (v[:name] || v["name"]).to_s, value: v.key?(:value) ? v[:value] : v["value"], type: v[:type] || v["type"], link_target: v[:link_target] || v["link_target"])
                          else
                            v
                          end
                        end
                      else
                        []
                      end.to_h { |cp| [cp.name.to_s, cp] }.freeze

        norm_styles = styles.is_a?(Elements::Styles) ? styles : Elements::Styles.new(styles || {})

        @sheets = sheets.freeze
        @shared_strings = shared_strings.freeze
        @styles = norm_styles
        @unmapped_data = unmapped
        @errors = errors&.freeze #: Array[String]?
        @defined_names = dns.freeze
        @workbook_properties = norm_wb_props
        @workbook_view = norm_wb_view
        @calc_properties = norm_calc_props
        @core_properties = norm_core
        @app_properties = norm_app
        @workbook_protection = norm_prot
        @custom_properties = norm_custom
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
      # @return [Enumerator, void]
      #: () { (Elements::Worksheet) -> void } -> void
      #: () -> Enumerator[Elements::Worksheet, void]
      def each(&)
        sheets.each(&)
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

      # Returns validation error messages for this workbook.
      # When +errors:+ was not explicitly provided at construction, validates the workbook
      # on demand against Excel specification limits across sheets, rows, columns, and cells.
      #
      # @return [Array<String>] Frozen array of validation error messages.
      # @api public
      #: () -> Array[String]
      def errors
        explicit = @errors
        return explicit unless explicit.nil?

        self.class.validate(@sheets, workbook_view: @workbook_view).freeze
      end

      # Returns whether the workbook is valid according to ECMA-376 and Microsoft Excel limits.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns a Hash mapping every declared value attribute name to its value,
      # computing {#errors} on demand when not explicitly supplied.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        result = super
        result[:errors] = errors if @errors.nil?
        result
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
        result[:errors] = errors if @errors.nil? && result.key?(:errors)
        result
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

      # Returns the active worksheet in the workbook, or the first worksheet if not set.
      #
      # @return [Elements::Worksheet, nil]
      # @api public
      #: () -> Elements::Worksheet?
      def active_sheet
        idx = active_sheet_index
        idx ? sheets[idx] : sheets.first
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
        idx = first_sheet_index
        idx ? sheets[idx] : sheets.first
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

      # Returns whether Excel is instructed to perform a full recalculation when loading the workbook.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calc_on_load?
        calc_properties.full_calc_on_load?
      end

      # Returns the defined name matching name (and optionally sheet), or nil.
      #
      # @example
      #   wb.defined_name("SalesTotal")
      #   wb.defined_name("Print_Area", sheet: "Sheet1")
      #
      # @param name [String] The defined name.
      # @param sheet [String, Symbol, Integer, nil] Optional sheet name or 0-based index.
      # @return [Elements::DefinedName, nil]
      # @api public
      #: (String name, ?sheet: (String | Symbol | Integer)?) -> Elements::DefinedName?
      def defined_name(name, sheet: nil)
        sheet_idx = case sheet
                    when Integer then sheet
                    when String, Symbol
                      target = sheet.to_s
                      sheets.find_index { |s| s.name == target }
                    end

        dn_name = ->(dn) { dn.respond_to?(:name) ? dn.name : dn[:name] }
        dn_local = ->(dn) { dn.respond_to?(:local_sheet_id) ? dn.local_sheet_id : dn[:local_sheet_id] }

        if sheet_idx
          defined_names.find { |dn| dn_name.call(dn) == name && dn_local.call(dn) == sheet_idx }
        else
          defined_names.find { |dn| dn_name.call(dn) == name && dn_local.call(dn).nil? } ||
            defined_names.find { |dn| dn_name.call(dn) == name }
        end
      end

      # Returns the worksheet at the given 0-based index or by name.
      #
      # @example
      #   wb.sheet(0)
      #   wb.sheet("Sales")
      #   wb.sheet(:Sales)
      #
      # @param identifier [Integer, String, Symbol] 0-based index or sheet name.
      # @return [Elements::Worksheet, nil]
      # @api public
      #: (?Integer | String | Symbol identifier) -> Elements::Worksheet?
      def sheet(identifier = 0)
        case identifier
        when Integer
          sheets[identifier]
        when String, Symbol
          target = identifier.to_s
          sheets.find { |s| s.name == target }
        end
      end
      alias [] sheet

      # Returns the formatted string representation of a cell's value in the specified sheet.
      #
      # @param sheet_identifier [Integer, String, untyped] 0-based index or sheet name.
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, nil] Optional 0-based column index.
      # @return [String, nil]
      # @api public
      #: (Integer | String | untyped sheet_identifier, String | Symbol | Integer ref_or_row, ?Integer? col) -> String?
      def formatted_value(sheet_identifier, ref_or_row, col = nil)
        target_sheet = sheet(sheet_identifier)
        target_sheet&.formatted_value(ref_or_row, col)
      end

      # Returns all embedded images across all worksheets.
      #
      # @return [Array<Elements::Image>]
      # @api public
      #: () -> Array[Elements::Image]
      def images
        sheets.flat_map(&:images)
      end

      # Returns all images anchored at a specific cell in the given worksheet.
      #
      # @param sheet_identifier [Integer, String, untyped] Sheet index or sheet name.
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, nil] Optional 0-based column index.
      # @return [Array<Elements::Image>]
      # @api public
      #: (Integer | String | untyped sheet_identifier, String | Symbol | Integer ref_or_row, ?Integer? col) -> Array[Elements::Image]
      def images_at(sheet_identifier, ref_or_row, col = nil)
        ident = sheet_identifier.is_a?(Symbol) ? sheet_identifier.to_s : sheet_identifier
        target_sheet = sheet(ident)
        return [] unless target_sheet

        target_sheet.images_at(ref_or_row, col)
      end

      # Loads all sheets into memory, returning an Elements::Workbook where every
      # worksheet is a fully-parsed Elements::Worksheet supporting coordinate random access.
      #
      # Returns an Array of all worksheet names.
      #
      # @return [Array<String, nil>]
      # @api public
      #: () -> Array[String?]
      def sheet_names
        sheets.map(&:name)
      end

      # Save the workbook to an XLSX file.
      #
      # @deprecated Use {Xlsxrb.write} instead. Removed in 0.3.0.
      # @example
      #   Xlsxrb.write("output.xlsx", wb)
      #
      # @param filepath [String, IO, StringIO] Destination file path or IO stream.
      # @param shared_strings [Boolean] Whether to intern strings into a shared strings table.
      # @param compression_level [Integer, nil] ZIP deflate compression level (0..9).
      # @param options [Hash] Optional write options forwarded to {Xlsxrb.write} (e.g. `password:`, `encryption_mode:`).
      # @return [void]
      # @api public
      #: (String | IO | StringIO filepath, ?shared_strings: bool, ?compression_level: Integer?, **untyped options) -> void
      def save(filepath, shared_strings: true, compression_level: nil, **options)
        Xlsxrb::Deprecation.warn("Elements::Workbook#save is deprecated and will be removed in 0.3.0; use Xlsxrb.write(filepath, workbook) instead.")
        Xlsxrb.write(filepath, self, shared_strings: shared_strings, compression_level: compression_level, **options)
      end

      # Serializes the workbook to a binary XLSX data string in memory.
      #
      # @deprecated Use {Xlsxrb.write} instead. Removed in 0.3.0.
      # @example Export workbook bytes
      #   data = Xlsxrb.write(wb)
      #
      # @param shared_strings [Boolean] Whether to intern strings into a shared strings table.
      # @param compression_level [Integer, nil] ZIP deflate compression level (0..9).
      # @param options [Hash] Additional write options forwarded to {Xlsxrb.write} (e.g. `password:`, `encryption_mode:`).
      # @return [String] Binary XLSX data.
      # @api public
      #: (?shared_strings: bool, ?compression_level: Integer?, **untyped options) -> String
      def to_data(shared_strings: true, compression_level: nil, **options)
        Xlsxrb::Deprecation.warn("Elements::Workbook#to_data is deprecated and will be removed in 0.3.0; use Xlsxrb.write(workbook) instead.")
        Xlsxrb.write(self, shared_strings: shared_strings, compression_level: compression_level, **options)
      end

      # Returns a new Workbook with attributes replaced, clearing stale unmapped/facade metadata
      # and keeping sheet-scoped print defined names synchronized when sheets change.
      #
      # @param changes [Hash]
      # @return [Elements::Workbook]
      # @api public
      #: (**untyped) -> Elements::Workbook
      def with(**changes)
        return self if changes.empty?

        updated = changes.dup
        if updated.key?(:sheets) && !updated.key?(:defined_names) && updated[:sheets].is_a?(Array)
          synced = sync_sheet_print_defined_names(updated[:sheets])
          updated[:defined_names] = synced if synced
        end

        unless updated.key?(:unmapped_data)
          cleaned = strip_stale_unmapped_data(updated)
          updated[:unmapped_data] = cleaned if cleaned
        end

        super(**updated)
      end

      # Validates workbook structure and Excel specification limits across sheets, rows, columns, and cells.
      #
      # @param sheets [Array<Elements::Worksheet>]
      # @param workbook_view [Elements::WorkbookView, nil]
      # @return [Array<String>] List of error messages.
      # @api private
      #: (untyped sheets, ?workbook_view: Elements::WorkbookView?) -> Array[String]
      def self.validate(sheets, workbook_view: nil)
        return ["sheets must be an Array (got #{sheets.class})"] unless sheets.is_a?(Array)
        return ["workbook must have at least one sheet"] if sheets.empty?

        errs = [] #: Array[String]
        errs << "workbook must have at least one visible sheet" if sheets.none? { |s| s.state == :visible }
        validate_duplicate_sheet_names_into(sheets, errs)
        validate_workbook_view_into(sheets, workbook_view, errs) if workbook_view
        sheets.each_with_index { |sheet, idx| validate_sheet_into(sheet, idx, errs) }
        errs
      end

      class << self
        private

        #: (Array[Elements::Worksheet] sheets, Array[String] errs) -> void
        def validate_duplicate_sheet_names_into(sheets, errs)
          grouped = {} #: Hash[String, Array[String]]
          sheets.each do |s|
            name = s.name
            next unless name.is_a?(String)

            (grouped[name.downcase] ||= []) << name
          end
          dups = grouped.values.select { |group| group.size > 1 }.flatten.uniq
          errs << "duplicate sheet name: #{dups.map(&:inspect).join(", ")} — sheet names must be unique" unless dups.empty?
        end

        #: (Array[Elements::Worksheet] sheets, Elements::WorkbookView view, Array[String] errs) -> void
        def validate_workbook_view_into(sheets, view, errs)
          active_idx = view.active_sheet_index
          unless active_idx.nil?
            if !active_idx.is_a?(Integer) || active_idx.negative? || active_idx >= sheets.size
              errs << "active_sheet_index #{active_idx.inspect} is out of bounds (0..#{sheets.size - 1})"
            elsif sheets[active_idx].state != :visible
              target = sheets[active_idx]
              errs << "active_sheet #{target.name.inspect} (index #{active_idx}) must be visible (got #{target.state.inspect})"
            end
          end

          first_idx = view.first_sheet_index
          return if first_idx.nil?
          return if first_idx.is_a?(Integer) && !first_idx.negative? && first_idx < sheets.size

          errs << "first_sheet_index #{first_idx.inspect} is out of bounds (0..#{sheets.size - 1})"
        end

        #: (Elements::Worksheet sheet, Integer idx, Array[String] errs) -> void
        def validate_sheet_into(sheet, idx, errs)
          prefix = "Sheet #{sheet.name.inspect} (index #{idx}): "
          sheet.errors.each { |err| errs << "#{prefix}#{err}" }
          errs << "#{prefix}invalid sheet state #{sheet.state.inspect} — allowed states are :visible, :hidden, :very_hidden" unless VALID_SHEET_STATES.include?(sheet.state)
          sheet.merged_cells.each do |range|
            errs << "#{prefix}invalid merge range format: #{range.inspect}" unless range.is_a?(String) && range.match?(MERGE_RANGE_PATTERN)
          end
          validate_sheet_columns_into(sheet.columns, prefix, errs)
          validate_sheet_rows_into(sheet.rows, prefix, errs)
        end

        #: (Array[Elements::Column] columns, String prefix, Array[String] errs) -> void
        def validate_sheet_columns_into(columns, prefix, errs)
          columns.each do |col|
            col.errors.each { |err| errs << "#{prefix}column #{col.index}: #{err}" }
            w = col.width
            errs << "#{prefix}column #{col.index}: width #{w.inspect} must be between 0 and 255 characters" if !w.nil? && !(w.is_a?(Numeric) && (0..255).cover?(w))
          end
        end

        #: (untyped rows, String prefix, Array[String] errs) -> void
        def validate_sheet_rows_into(rows, prefix, errs)
          return unless rows.is_a?(Array)

          rows.each do |row|
            row.errors.each { |err| errs << "#{prefix}row #{row.index}: #{err}" }
            h = row.height
            errs << "#{prefix}row #{row.index}: height #{h.inspect} must be between 0 and 409 points" if !h.nil? && !(h.is_a?(Numeric) && (0..409).cover?(h))
            cells = row.cells
            next unless cells.is_a?(Array)

            cells.each do |cell|
              cell_errs = cell.errors.empty? ? Cell.validate(cell.row_index, cell.column_index, cell.value) : cell.errors
              cell_errs.each { |err| errs << "#{prefix}row #{row.index}, column #{cell.column_index}: #{err}" }
            end
          end
        end
      end

      private

      #: (Hash[Symbol, untyped] updated) -> Hash[untyped, untyped]?
      def strip_stale_unmapped_data(updated)
        return nil unless unmapped_data.is_a?(Hash)

        changed_keys = STALE_UNMAPPED_KEYS.select { |k| updated.key?(k) }
        return nil if changed_keys.empty?

        facade = unmapped_data[:facade]
        has_facade = facade.is_a?(Hash)
        stale_top = changed_keys.any? { |k| unmapped_data.key?(k) }
        stale_facade = has_facade && changed_keys.any? { |k| facade.key?(k) }
        return nil unless stale_top || stale_facade

        cleaned = unmapped_data.dup
        if stale_facade
          cleaned_facade = facade.dup
          changed_keys.each { |k| cleaned_facade.delete(k) }
          cleaned[:facade] = cleaned_facade
        end
        changed_keys.each { |k| cleaned.delete(k) } if stale_top
        cleaned
      end

      #: (Array[untyped] new_sheets) -> Array[Elements::DefinedName]?
      def sync_sheet_print_defined_names(new_sheets)
        dns = nil #: Array[Elements::DefinedName]?
        if new_sheets.size < sheets.size
          dns = defined_names.dup
          dns.reject! do |dn|
            %w[_xlnm.Print_Area _xlnm.Print_Titles].include?(dn.name) &&
              !dn.local_sheet_id.nil? && dn.local_sheet_id >= new_sheets.size
          end
        end

        new_sheets.each_with_index do |new_ws, idx|
          old_ws = sheets[idx]
          new_name = new_ws.name || "Sheet#{idx + 1}"
          old_name = old_ws&.name
          renamed = !old_ws.nil? && new_name != old_name

          if new_ws.print_area != old_ws&.print_area || (renamed && !new_ws.print_area.nil?)
            dns ||= defined_names.dup
            dns.reject! { |dn| matches_sheet_print_dn?(dn, "_xlnm.Print_Area", idx, old_name, new_name) }
            if new_ws.print_area
              quoted = DslHelpers.quote_sheet_name(new_name)
              val = new_ws.print_area.split(",").map { |part| "#{quoted}!#{DslHelpers.absolute_range(part.strip)}" }.join(",")
              dns << Elements::DefinedName.new(name: "_xlnm.Print_Area", value: val, local_sheet_id: idx)
            end
          end

          next unless new_ws.print_titles != old_ws&.print_titles || (renamed && !new_ws.print_titles.nil?)

          dns ||= defined_names.dup
          dns.reject! { |dn| matches_sheet_print_dn?(dn, "_xlnm.Print_Titles", idx, old_name, new_name) }
          next unless new_ws.print_titles

          pt = new_ws.print_titles
          quoted = DslHelpers.quote_sheet_name(new_name)
          parts = [] #: Array[String]
          parts << "#{quoted}!$#{pt.columns.sub(":", ":$")}" if pt.columns
          parts << "#{quoted}!$#{pt.rows.sub(":", ":$")}" if pt.rows
          dns << Elements::DefinedName.new(name: "_xlnm.Print_Titles", value: parts.join(","), local_sheet_id: idx) unless parts.empty?
        end

        return nil if dns.nil? || dns == defined_names

        dns
      end

      #: (Elements::DefinedName defined_name_entry, String target_name, Integer idx, String? old_name, String new_name) -> bool
      def matches_sheet_print_dn?(defined_name_entry, target_name, idx, old_name, new_name)
        return false unless defined_name_entry.name == target_name
        return true if !defined_name_entry.local_sheet_id.nil? && defined_name_entry.local_sheet_id == idx
        return true if defined_name_entry.local_sheet_name && [old_name, new_name].include?(defined_name_entry.local_sheet_name)
        return false unless defined_name_entry.local_sheet_id.nil? && defined_name_entry.value

        [old_name, new_name].compact.uniq.any? do |sname|
          defined_name_entry.value.start_with?("#{DslHelpers.quote_sheet_name(sname)}!", "#{sname}!")
        end
      end
    end
  end
end
