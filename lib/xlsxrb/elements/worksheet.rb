# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Represents a single fully parsed, in-memory worksheet in a workbook.
    # Provides coordinate random access (sheet["A1"]), row lookups (row_at),
    # and immutable cell updates (update_cell).
    #
    # @example Access cells and rows
    #   workbook = Xlsxrb.load("report.xlsx")
    #   sheet = workbook.sheet(0)
    #   cell = sheet["A1"]
    #   row = sheet.row_at(0)
    #
    # @api public
    class Worksheet
      [Enumerable, CoordinateAccess].each { |m| include m }

      # @return [Array<Hash[Symbol, untyped]>]
      #
      # Corresponds to ECMA-376 Part 4 §18.3.1.18 (<conditionalFormatting> and <cfRule> elements).
      # In the OpenXML specification, conditional formatting definitions are emitted as
      # `<conditionalFormatting>` elements containing individual rule definitions (`<cfRule>`).
      # While ECMA-376 uses the uncountable noun `conditionalFormatting` as the XML element name,
      # xlsxrb exposes these rules collectively as {#conditional_formats} (Array of Hashes)
      # to maintain symmetric plural collection naming alongside other collections
      # (e.g. {#tables}, {#data_validations}, {#merged_cells}) and paired with the singular builder
      # method {WorksheetBuilder#conditional_format}.
      #
      # @api public
      attr_reader :conditional_formats #: Array[Elements::ConditionalFormat]

      # Worksheet name displayed on the sheet tab, or nil when unnamed.
      attr_reader :name #: String?
      # Raw sparse rows parsed from the worksheet XML (unaffected by trim_empty_rows / pad_empty_rows / pad_empty_cells).
      attr_reader :rows #: Array[Elements::Row]
      # Column definitions (widths, styles, outline levels) in this worksheet.
      attr_reader :columns #: Array[Elements::Column]
      # Embedded charts anchored in this worksheet.
      attr_reader :charts #: Array[Elements::Chart]
      # Data validation rules configured on this worksheet.
      attr_reader :data_validations #: Array[Elements::DataValidation]
      # Preserved OpenXML worksheet attributes or parts not mapped to first-class accessors.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Validation errors recorded for this worksheet.
      attr_reader :errors #: Array[Elements::ValidationError]
      # Sheet visibility state (:visible, :hidden, or :very_hidden).
      attr_reader :state #: (Symbol | String)
      # Hyperlinks keyed by uppercase cell reference (e.g. "A1"). In 0.4.0 this is an Array of the
      # hyperlinks, each with its {Elements::Hyperlink#ref}; {#hyperlinks_by_ref} is the Hash.
      attr_reader :hyperlinks #: Hash[String, Elements::Hyperlink]
      # Legacy cell note comments in this worksheet.
      attr_reader :comments #: Array[Elements::Comment]
      # Embedded images anchored in this worksheet.
      attr_reader :images #: Array[Elements::Image]
      # Workbook styles table reference associated with this worksheet, or nil.
      attr_reader :styles #: (Elements::Styles | Hash[untyped, untyped])?
      # Print area range reference (e.g. "A1:D20"), or nil.
      attr_reader :print_area #: String?
      # Repeating print title row/column settings, or nil.
      attr_reader :print_titles #: Elements::PrintTitles?
      # Sparkline groups defined in this worksheet.
      attr_reader :sparkline_groups #: Array[Elements::SparklineGroup]
      # Merged cell range references (e.g. ["A1:C1"]).
      attr_reader :merged_cells #: Array[String]
      # Auto-filter range reference (e.g. "A1:D10"), or nil.
      attr_reader :auto_filter #: String?
      # Structured Excel tables defined in this worksheet.
      attr_reader :tables #: Array[Elements::Table]
      # Drawing shapes anchored in this worksheet.
      attr_reader :shapes #: Array[Elements::Shape]
      # Freeze pane configuration, or nil.
      attr_reader :freeze_pane #: Elements::FreezePane?
      # Page setup configuration for printing.
      attr_reader :page_setup #: Elements::PageSetup
      # Page margin configuration for printing, or nil.
      attr_reader :page_margins #: Elements::PageMargins?
      # Header and footer text configuration for printing.
      attr_reader :header_footer #: Elements::HeaderFooter
      # Print options configuration (grid lines, headings, centering).
      attr_reader :print_options #: Elements::PrintOptions
      # Worksheet protection settings, or nil.
      attr_reader :sheet_protection #: Elements::SheetProtection?
      # Sheet view configuration (zoom, grid lines, selection).
      attr_reader :sheet_view #: Elements::SheetView
      # Sheet properties (tab color, outline, code name, page fit).
      attr_reader :sheet_properties #: Elements::SheetProperties
      # Sheet format properties (default row height and column width).
      attr_reader :sheet_format #: Elements::SheetFormat
      # Horizontal page break definitions.
      attr_reader :row_breaks #: Array[Elements::PageBreak]
      # Vertical page break definitions.
      attr_reader :column_breaks #: Array[Elements::PageBreak]
      # Protected cell ranges enabled when sheet protection is active.
      attr_reader :protected_ranges #: Array[Elements::ProtectedRange]
      # Cell watch formulas displayed in the Watch Window.
      attr_reader :cell_watches #: Array[String]
      # Ignored error rules for this worksheet.
      attr_reader :ignored_errors #: Array[Elements::IgnoredError]
      # Phonetic guide properties, or nil.
      attr_reader :phonetic_properties #: Elements::PhoneticProperties?
      # The active cell and the selected ranges of each pane of the sheet view. A sheet that is
      # neither frozen nor split has one pane.
      attr_reader :selections #: Array[Elements::Selection]
      # Sheet background image metadata and binary data, or nil.
      attr_reader :background_image #: Elements::BackgroundImage?
      # Modern threaded comments in this worksheet.
      attr_reader :threaded_comments #: Array[Elements::ThreadedComment]
      # Pivot tables referencing this worksheet.
      attr_reader :pivot_tables #: Array[Elements::PivotTable]
      # Split pane configuration, or nil.
      attr_reader :split_pane #: Elements::SplitPane?
      # Auto-filter column criteria keyed by 0-based column index.
      attr_reader :filter_columns #: Hash[Integer, Elements::FilterColumn]
      # Auto-filter sort state, or nil.
      attr_reader :sort_state #: Elements::SortState?
      # Header and footer VML images attached to this worksheet.
      attr_reader :header_footer_images #: Array[Elements::HeaderFooterImage]

      # Support array pattern matching.
      #
      # @return [Array<Object>]
      # @api public
      #: () -> Array[untyped]
      def deconstruct
        [name, rows, columns].freeze
      end

      # Returns worksheet calculation properties (<sheetCalcPr>), or nil if none configured.
      #
      # @return [Elements::SheetCalculationProperties, nil]
      # @api public
      #: () -> Elements::SheetCalculationProperties?
      def sheet_calculation_properties
        @sheet_calc_pr
      end

      # Returns worksheet calculation properties (<sheetCalcPr>), or nil if none configured.
      #
      # @return [Elements::SheetCalculationProperties, nil]
      # @deprecated Removed in 0.4.0. Use {#sheet_calculation_properties}.
      # @api public
      #: () -> Elements::SheetCalculationProperties?
      def sheet_calc_properties
        Deprecation.warn("Elements::Worksheet#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.")
        @sheet_calc_pr
      end

      # Returns the active cell and range selection in the sheet view, or nil. A sheet built with
      # several returns them all, and one read from a file returns the last.
      #
      # @return [Elements::Selection, Array<Elements::Selection>, nil]
      # @deprecated Removed in 0.4.0. Use {#selections}, which is always an Array.
      # @api public
      #: () -> (Elements::Selection | Array[Elements::Selection])?
      def selection
        Deprecation.warn("Elements::Worksheet#selection is deprecated and will be removed in 0.4.0; use selections, which is always an Array.")
        @selection
      end

      # @param name [String] The worksheet name (max 31 characters).
      # @param rows [Array<Elements::Row>] Rows in the sheet.
      # @param columns [Array<Elements::Column>] Column definitions.
      # @param charts [Array<Hash>] Charts in the sheet.
      # @param conditional_formats [Array<Hash, Elements::ConditionalFormat>] Conditional formatting rules.
      # @param data_validations [Array<Hash>] Data validation rules.
      # @param unmapped_data [Hash] Additional metadata for round-tripping.
      # @param errors [Array<Elements::ValidationError, String>, nil] Validation errors; a String is the message of an error.
      # @param state [Symbol] Sheet visibility state (:visible, :hidden, or :very_hidden).
      # @param hyperlinks [Hash{String => Hash}, Array<Elements::Hyperlink>] Hyperlinks by cell reference, or a list of them.
      # @param comments [Array<Hash>] Comments and notes in the sheet.
      # @param images [Array<Elements::Image>] Embedded images in the sheet.
      # @param styles [Hash, nil] Optional parsed styles hash.
      # @param dimension [String, nil] Sheet dimension reference string (e.g. "A1:Z50000").
      # @param trim_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to {#each_row}, {#each_cell}, or {#each_row_values}.
      # @param pad_empty_rows [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
      # @param pad_empty_cells [Boolean] Deprecated and removed in 0.4.0; pass it to the same methods.
      # @param print_area [String, nil] Sheet print area range (e.g. "A1:H50").
      # @param print_titles [Hash, nil] Repeating print title rows/cols (e.g. { rows: "1:2", cols: "A:B" }).
      # @param sparkline_groups [Array<Hash>] Sparkline groups in the sheet.
      # @param merged_cells [Array<String>] Merged cell ranges (e.g. ["A1:B2"]).
      # @param auto_filter [String, nil] AutoFilter range (e.g. "A1:E10").
      # @param tables [Array<Hash>] Table definitions in the sheet.
      # @param shapes [Array<Hash>] Shape definitions in the sheet.
      # @param freeze_pane [Hash, nil] Freeze pane settings (e.g. { row: 1, col: 0 }).
      # @param page_setup [Hash] Page setup properties (e.g. orientation, paper size).
      # @param page_margins [Hash, nil] Page margins settings.
      # @param header_footer [Hash] Header and footer configurations.
      # @param print_options [Hash] Print options (e.g. gridlines, headings).
      # @param sheet_protection [Hash, nil] Sheet protection settings.
      # @param sheet_view [Hash] Sheet view configurations (e.g. zoom, gridlines).
      # @param sheet_properties [Hash] Sheet properties (e.g. tabColor, outlinePr).
      # @param sheet_format [Hash] Sheet format properties (e.g. defaultRowHeight, defaultColWidth).
      # @param row_breaks [Array<Integer | Hash>] Explicit page row breaks.
      # @param column_breaks [Array<Integer | Hash>] Explicit page column breaks.
      # @param protected_ranges [Array<Hash>] Protected range definitions.
      # @param cell_watches [Array<String>] Watched cell references.
      # @param ignored_errors [Array<Hash>] Ignored error rules.
      # @param phonetic_properties [Hash, nil] Phonetic text properties.
      # @param selection [Hash, Array<Hash>, nil] Active cell and selection settings.
      # @param selections [Array<Hash>, nil] The selection of each pane; giving +selection+ too raises ArgumentError.
      # @param sheet_calc_properties [Hash, nil] Worksheet calculation properties.
      # @param sheet_calculation_properties [Hash, nil] The name that version 0.4.0 gives +sheet_calc_properties+;
      #   giving both raises ArgumentError.
      # @param background_image [Hash, nil] Worksheet background image specification.
      # @param threaded_comments [Array<Hash>] Threaded comments in the sheet.
      #: (name: String?, ?rows: Array[Elements::Row]?, ?columns: Array[Elements::Column | Hash[Symbol, untyped]]?, ?charts: Array[untyped]?, ?data_validations: Array[untyped]?, ?unmapped_data: Hash[untyped, untyped]?, ?errors: Array[Elements::ValidationError | String]?, ?conditional_formats: Array[untyped]?, ?state: (Symbol | String)?, ?hyperlinks: (Hash[String, untyped] | Array[untyped])?, ?comments: Array[untyped]?, ?images: Array[Elements::Image | Hash[Symbol, untyped]]?, ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?date1904: bool, ?dimension: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?print_area: String?, ?print_titles: untyped, ?sparkline_groups: Array[untyped]?, ?merged_cells: Array[String]?, ?auto_filter: String?, ?tables: Array[untyped]?, ?shapes: Array[untyped]?, ?freeze_pane: untyped, ?page_setup: untyped?, ?page_margins: untyped, ?header_footer: untyped?, ?print_options: untyped?, ?sheet_protection: untyped, ?sheet_view: untyped?, ?sheet_properties: untyped?, ?sheet_format: untyped?, ?row_breaks: Array[untyped]?, ?column_breaks: Array[untyped]?, ?protected_ranges: Array[untyped]?, ?cell_watches: Array[String]?, ?ignored_errors: Array[untyped]?, ?phonetic_properties: untyped, ?selection: untyped, ?selections: Array[untyped]?, ?sheet_calc_properties: untyped, ?sheet_calculation_properties: untyped, ?background_image: untyped, ?threaded_comments: Array[untyped]?, ?pivot_tables: Array[untyped]?, ?split_pane: untyped, ?filter_columns: Hash[Integer, untyped]?, ?sort_state: untyped, ?header_footer_images: Array[untyped]?) -> void
      def initialize(name:, rows: nil, columns: nil, charts: nil, data_validations: nil, unmapped_data: nil, errors: nil, conditional_formats: nil, state: nil, hyperlinks: nil, comments: nil, images: nil, styles: nil, date1904: false, dimension: nil, trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, print_area: nil, print_titles: nil, sparkline_groups: nil, merged_cells: nil, auto_filter: nil, tables: nil, shapes: nil, freeze_pane: nil, page_setup: nil, page_margins: nil, header_footer: nil, print_options: nil, sheet_protection: nil, sheet_view: nil, sheet_properties: nil, sheet_format: nil, row_breaks: nil, column_breaks: nil, protected_ranges: nil, cell_watches: nil, ignored_errors: nil, phonetic_properties: nil, selection: nil, selections: nil, sheet_calc_properties: nil, sheet_calculation_properties: nil, background_image: nil, threaded_comments: nil, pivot_tables: nil, split_pane: nil, filter_columns: nil, sort_state: nil, header_footer_images: nil)
        @name = name
        @rows = (rows || []).freeze
        previous = -1
        @rows_in_order = @rows.all? { |row| row.is_a?(Row) && row.index.is_a?(Integer) && row.index > previous && (previous = row.index) } #: bool
        @columns = self.class.with_elements(:columns, Column, columns)
        @charts = self.class.elements_of(Chart, charts)
        @conditional_formats = self.class.with_elements(:conditional_formats, ConditionalFormat, conditional_formats)
        @data_validations = self.class.elements_of(DataValidation, data_validations)
        @unmapped_data = unmapped_data || {}
        computed_errors = errors ? ValidationError.list(errors) : self.class.validate(@name, @rows)
        @errors = computed_errors.freeze
        @state = Enums.from_xml(:sheet_state, state || :visible)
        # Links are also taken as a list, as comments are, since each can hold its place.
        hyperlinks = hyperlinks.map { |link| link.is_a?(Array) ? link : [self.class.element(Hyperlink, link).ref, link] } if hyperlinks.is_a?(Array)
        raise ArgumentError, "hyperlinks must be a Hash with cell references as keys, or an Array of links (got #{hyperlinks.inspect})" unless hyperlinks.nil? || hyperlinks.is_a?(Hash) || hyperlinks.is_a?(Array)

        @hyperlinks = hyperlinks.to_h do |ref, hl|
          # A cell looks its link up by the reference in capitals.
          ref = ref.to_s.delete("$").upcase
          hl_obj = case hl
                   when Hash
                     Hyperlink.new(**hl, ref: ref)
                   when String
                     Hyperlink.new(url: hl, ref: ref)
                   when Hyperlink
                     hl.ref == ref ? hl : hl.with(ref: ref)
                   else
                     hl
                   end
          [ref, hl_obj]
        end
        @range_links = DslHelpers.range_links(@hyperlinks)
        @comments = self.class.elements_of(Comment, comments).map do |comment|
          # A builder takes "a2" and "$A$2" as well, and a cell looks its comment up by the reference in capitals.
          ref = comment.ref.is_a?(String) ? comment.ref.delete("$").upcase : comment.ref
          ref == comment.ref ? comment : comment.with(ref: ref)
        end.freeze
        @images = self.class.with_elements(:images, Image, images)
        @styles = styles
        @date1904 = date1904 ? true : false
        @dimension = dimension
        @print_area = print_area
        @print_titles = case print_titles
                        when nil, PrintTitles then print_titles
                        else
                          PrintTitles.new(rows: DslHelpers.normalize_print_titles_rows(print_titles[:rows]),
                                          columns: DslHelpers.normalize_print_titles_columns(print_titles[:columns] || print_titles[:cols]))
                        end
        @sparkline_groups = self.class.list(:sparkline_groups, sparkline_groups).map do |sg|
          case sg
          when Hash
            sls = (sg[:sparklines] || []).map do |s|
              case s
              when Hash
                sqref = s[:sqref] || s[:location_ref] || s[:location]
                formula = s[:formula] || s[:data_ref] || s[:f] || s[:data]
                Sparkline.new(sqref: sqref&.to_s, formula: formula&.to_s)
              when Sparkline then s
              else Sparkline.new(sqref: s.to_s)
              end
            end
            SparklineGroup.new(**sg, sparklines: sls)
          else sg
          end
        end
        @trim_empty_rows = trim_empty_rows ? true : false
        @pad_empty_rows = pad_empty_rows ? true : false
        @pad_empty_cells = pad_empty_cells ? true : false
        # A worksheet stops keeping these in 0.4.0 (ADR 0035). The entry points warn for the ones they pass on.
        Deprecation.warn(ROW_ITERATION_ATTRIBUTES_MESSAGE) if (@trim_empty_rows || @pad_empty_rows || @pad_empty_cells) && !Deprecation.called_from_library?
        @threaded_comments = self.class.elements_of(ThreadedComment, threaded_comments)
        @merged_cells = self.class.list(:merged_cells, merged_cells)
        @auto_filter = auto_filter
        @tables = self.class.list(:tables, tables).map do |tb|
          case tb
          when Hash
            cols = (tb[:columns] || []).each_with_index.map do |col, idx|
              case col
              when Hash, TableColumn then self.class.element(TableColumn, col)
              else TableColumn.new(name: col.to_s, id: idx + 1)
              end
            end
            # Table.new builds the TableStyleInfo when this is a Hash.
            Table.new(**tb, columns: cols, style_info: tb[:style_info].nil? ? Table.style_info_from(tb) : tb[:style_info])
          else tb
          end
        end
        @shapes = self.class.elements_of(Shape, shapes)
        @freeze_pane = self.class.optional_element(FreezePane, freeze_pane)
        @page_setup = self.class.element(PageSetup, page_setup)
        @page_margins = self.class.optional_element(PageMargins, page_margins)
        @header_footer = self.class.element(HeaderFooter, header_footer)
        @print_options = self.class.element(PrintOptions, print_options)
        @sheet_protection = self.class.optional_element(SheetProtection, sheet_protection)
        @sheet_view = self.class.element(SheetView, sheet_view)
        @sheet_properties = case sheet_properties
                            when SheetProperties then sheet_properties
                            else SheetProperties.new(**Color.fold_tab_color(sheet_properties || {}))
                            end
        @sheet_format = self.class.element(SheetFormat, sheet_format || @unmapped_data[:sheet_format])
        @row_breaks = self.class.list(:row_breaks, row_breaks).map do |brk|
          case brk
          when Hash, PageBreak then self.class.element(PageBreak, brk)
          else PageBreak.new(id: brk.to_i, max: 16_383, manual: true)
          end
        end
        @column_breaks = self.class.list(:column_breaks, column_breaks).map do |brk|
          case brk
          when Hash, PageBreak then self.class.element(PageBreak, brk)
          else PageBreak.new(id: Cell._column_index(brk), max: 1_048_575, manual: true)
          end
        end
        @protected_ranges = self.class.elements_of(ProtectedRange, protected_ranges || @unmapped_data[:protected_ranges])
        @cell_watches = self.class.list(:cell_watches, cell_watches || @unmapped_data[:cell_watches])
        @ignored_errors = self.class.elements_of(IgnoredError, ignored_errors || @unmapped_data[:ignored_errors])
        @phonetic_properties = self.class.optional_element(PhoneticProperties, phonetic_properties || @unmapped_data[:phonetic_properties])
        raise ArgumentError, "#{self.class} takes :selections or :selection, not both" if selection && selections

        @selections = self.class.elements_of(Selection, selections || [selection].flatten.compact)
        @selection = selection.is_a?(Array) ? @selections : @selections.last
        raise ArgumentError, "#{self.class} takes :sheet_calculation_properties or :sheet_calc_properties, not both" if sheet_calc_properties && sheet_calculation_properties

        calc = sheet_calculation_properties || sheet_calc_properties || @unmapped_data[:sheet_calc_properties] || @unmapped_data[:sheet_calc_pr]
        @sheet_calc_pr = self.class.optional_element(SheetCalculationProperties, calc)
        @background_image = self.class.optional_element(BackgroundImage, background_image || @unmapped_data[:background_image])
        @pivot_tables = self.class.elements_of(PivotTable, pivot_tables || @unmapped_data[:pivot_tables])
        @split_pane = self.class.optional_element(SplitPane, split_pane || @unmapped_data[:split_pane])
        @filter_columns = FilterColumn.by_index(filter_columns || @unmapped_data[:filter_columns] || {})
        @sort_state = self.class.optional_element(SortState, sort_state || @unmapped_data[:sort_state])
        @header_footer_images = self.class.elements_of(HeaderFooterImage, header_footer_images || @unmapped_data[:header_footer_images])
        # A frozen worksheet cannot work these out when they are first asked for.
        @comments_by_ref = comments_by_cell
        @threaded_comments_by_ref = threaded_comments_by_cell
        # The rows are frozen by Row. Every other attribute is frozen here with what it holds, as a copy when
        # the caller gave an object that is not frozen (ADR 0015).
        (instance_variables - ROW_ATTRIBUTES).each { |name| instance_variable_set(name, Elements.frozen_value(instance_variable_get(name))) }
        freeze
      end

      # Returns whether trailing empty rows are omitted during iteration.
      #
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Pass +trim_empty_rows:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
      # @api public
      #: () -> bool
      def trim_empty_rows?
        Deprecation.warn("Elements::Worksheet#trim_empty_rows? is deprecated and will be removed in 0.4.0; pass trim_empty_rows: to each, each_row, each_cell, or each_row_values.", uplevel: nil)
        @trim_empty_rows
      end

      # Returns whether empty rows are yielded for skipped row numbers during iteration.
      #
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Pass +pad_empty_rows:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
      # @api public
      #: () -> bool
      def pad_empty_rows?
        Deprecation.warn("Elements::Worksheet#pad_empty_rows? is deprecated and will be removed in 0.4.0; pass pad_empty_rows: to each, each_row, each_cell, or each_row_values.", uplevel: nil)
        @pad_empty_rows
      end

      # Returns whether missing cells within rows are padded during iteration.
      #
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Pass +pad_empty_cells:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
      # @api public
      #: () -> bool
      def pad_empty_cells?
        Deprecation.warn("Elements::Worksheet#pad_empty_cells? is deprecated and will be removed in 0.4.0; pass pad_empty_cells: to each, each_row, each_cell, or each_row_values.", uplevel: nil)
        @pad_empty_cells
      end

      # Returns whether the worksheet uses the 1904 date system.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def date1904?
        @date1904
      end

      # Returns the worksheet dimension reference string (e.g. "A1:Z50000"),
      # or computes it dynamically from rows if not explicitly set.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def dimension
        @dimension || compute_dimension
      end

      # Returns the worksheet tab color specification, or nil if not set.
      #
      # @return [String, Hash, nil] RGB hex string (e.g. "FFFF0000") or color hash (e.g. { theme: 3, tint: -0.5 }).
      # @api public
      #: () -> (String | Hash[Symbol, untyped])?
      #: () -> Elements::Color?
      def tab_color
        sheet_properties.tab_color
      end

      # Returns the internal VBA or application code name of the worksheet, or nil if not specified.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def code_name
        sheet_properties.code_name
      end

      # Returns whether fit-to-page is enabled for page setup on this worksheet.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def fit_to_page?
        sheet_properties.fit_to_page?
      end

      # Returns whether full calculation on load is enabled on this worksheet.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def full_calculation_on_load?
        @sheet_calc_pr&.full_calculation_on_load? || false
      end

      # Returns whether full calculation on load is enabled on this worksheet.
      #
      # @return [Boolean]
      # @deprecated Removed in 0.4.0. Use {#full_calculation_on_load?}.
      # @api public
      #: () -> bool
      def full_calc_on_load?
        Deprecation.warn("Elements::Worksheet#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.")
        full_calculation_on_load?
      end

      # Returns the outline settings of the worksheet: where the summary rows and columns of grouped
      # rows and columns sit, and whether outline symbols and outline styles are used.
      #
      # The object equals the one that +outline_properties+ of the sheet returns while the workbook
      # is built or streamed. A sheet without outline settings gives one whose attributes are all nil.
      #
      # @example
      #   sheet.outline_properties.summary_below? #=> false
      #
      # @return [Elements::OutlineProperties]
      # @api public
      #: () -> Elements::OutlineProperties
      def outline_properties
        OutlineProperties.new(**sheet_properties.to_h.slice(*DslHelpers::OUTLINE_PROPERTY_KEYS))
      end

      # Iterate over rows in the worksheet.
      # When combined, +pad_empty_rows+ fills skipped row indices before +trim_empty_rows+ omits trailing empty rows,
      # and +pad_empty_cells+ fills missing columns from 0 up to each row's maximum column index.
      #
      # @example
      #   sheet.each do |row|
      #     puts row.to_a.inspect
      #   end
      #
      # @overload each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @yield [row]
      #   @yieldparam row [Elements::Row]
      #   @return [void]
      #
      # @overload each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @return [Enumerator<Elements::Row, void>]
      #
      # @api public
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (Elements::Row) -> void } -> void
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[Elements::Row, void]
      def each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &)
        return to_enum(:each, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block_given?

        each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells, &)
      end

      # Iterate over rows in the worksheet.
      # When combined, +pad_empty_rows+ fills skipped row indices before +trim_empty_rows+ omits trailing empty rows,
      # and +pad_empty_cells+ fills missing columns from 0 up to each row's maximum column index.
      #
      # @example
      #   sheet.each_row do |row|
      #     puts "Row #{row.index}: #{row.to_a.inspect}"
      #   end
      #
      # @overload each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @yield [row]
      #   @yieldparam row [Elements::Row]
      #   @return [void]
      #
      # @overload each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @return [Enumerator<Elements::Row, void>]
      #
      # @api public
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (Elements::Row) -> void } -> void
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[Elements::Row, void]
      def each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
        return to_enum(:each_row, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block_given?

        trim = trim_empty_rows.nil? ? @trim_empty_rows : trim_empty_rows
        pad_rows = pad_empty_rows.nil? ? @pad_empty_rows : pad_empty_rows
        pad_cells = pad_empty_cells.nil? ? @pad_empty_cells : pad_empty_cells

        next_index = 0
        (trim ? rows.reverse.drop_while(&:empty?).reverse : rows).each do |row|
          (next_index...row.index).each { |index| yield Row.new(index: index) } if pad_rows
          yield(pad_cells ? row.padded : row)
          next_index = row.index + 1
        end
      end

      # Iterates over row values as Arrays.
      #
      # @overload each_row_values(type_cast: false, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
      #   @param type_cast [Boolean] Whether to coerce date/time serial numbers into Date/Time instances.
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @yield [values]
      #   @yieldparam values [Array<Object>] Row values array.
      #   @return [void]
      #
      # @overload each_row_values(type_cast: false, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
      #   @param type_cast [Boolean] Whether to coerce date/time serial numbers into Date/Time instances.
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
      #   @return [Enumerator<Array<Object>, void>]
      #
      # @api public
      #: (?type_cast: bool, ?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (Array[untyped]) -> void } -> void
      #: (?type_cast: bool, ?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[Array[untyped], void]
      def each_row_values(type_cast: false, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
        return to_enum(:each_row_values, type_cast: type_cast, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block

        each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) do |row|
          block.call(row.values(type_cast: type_cast))
        end
      end

      # Iterate over all cells across rows, applying sheet or per-call read options
      # (+trim_empty_rows+, +pad_empty_rows+, +pad_empty_cells+).
      #
      # @overload each_cell(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
      #   @yield [cell]
      #   @yieldparam cell [Elements::Cell]
      #   @return [void]
      #
      # @overload each_cell(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
      #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
      #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
      #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
      #   @return [Enumerator<Elements::Cell, void>]
      #
      # @api public
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (Elements::Cell) -> void } -> void
      #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[Elements::Cell, void]
      def each_cell(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &)
        return to_enum(:each_cell, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block_given?

        each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) do |row|
          row.each_cell(&)
        end
      end

      # Returns all images anchored at a specific cell reference or 0-based coordinate.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Array<Elements::Image>]
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Array[Elements::Image]
      def images_at(ref_or_row, col = nil)
        ref = DslHelpers.lookup_reference(:images_at, ref_or_row, col)
        images.select { |img| img.ref == ref }
      end

      # Returns whether the worksheet is valid according to OOXML specifications.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
      end

      # Returns a one-line summary with the number of rows and columns instead of every cell.
      #
      # @return [String]
      #: () -> String
      def inspect
        "#<#{self.class} name=#{name.inspect}, state=#{state.inspect}, dimension=#{dimension.inspect}, rows=#{rows.size}, columns=#{columns.size}>"
      end

      # Returns whether the worksheet is hidden (:hidden or :very_hidden).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @state == :hidden || @state == :very_hidden
      end

      # Returns whether the worksheet is visible.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def visible?
        @state == :visible
      end

      # Returns whether the worksheet is very hidden (:very_hidden).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def very_hidden?
        @state == :very_hidden
      end

      # Returns the hyperlinks of the sheet by the reference of their cell or range (e.g. "A1").
      #
      # @return [Hash{String => Elements::Hyperlink}]
      # @api public
      #: () -> Hash[String, Elements::Hyperlink]
      def hyperlinks_by_ref
        @hyperlinks
      end

      # Returns the hyperlink of the given cell, or nil. A link on a range is that of each cell in it, and its
      # range gives it too.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::Hyperlink, nil]
      # @api public
      #: (String | Symbol | Integer | nil ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Hyperlink?
      def hyperlink(ref_or_row, col = nil)
        ref = DslHelpers.lookup_reference(:hyperlink, ref_or_row, col, ranges: true)
        @hyperlinks[ref] || DslHelpers.covering_link(@range_links, ref)
      end

      # Returns comment metadata for the given cell reference, or nil.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::Comment, nil]
      # @api public
      #: (String | Symbol | Integer | nil ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Comment?
      def comment(ref_or_row, col = nil)
        ref = DslHelpers.lookup_reference(:comment, ref_or_row, col)
        comments_by_ref[ref]
      end

      # Returns comments indexed by cell reference.
      #
      # @return [Hash<String, Elements::Comment>]
      # @api public
      attr_reader :comments_by_ref #: Hash[String, Elements::Comment]

      # Returns the root threaded comment for the given cell reference, or nil.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::ThreadedComment, nil]
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::ThreadedComment?
      def threaded_comment(ref_or_row, col = nil)
        ref = DslHelpers.lookup_reference(:threaded_comment, ref_or_row, col)
        threaded_comments_by_ref[ref]&.first
      end

      # Returns threaded comments for the given cell reference, or empty array.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Array<Elements::ThreadedComment>]
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Array[Elements::ThreadedComment]
      def threaded_comments_at(ref_or_row, col = nil)
        ref = DslHelpers.lookup_reference(:threaded_comments_at, ref_or_row, col)
        threaded_comments_by_ref[ref] || EMPTY_ARRAY
      end

      # Returns threaded comments indexed by cell reference.
      #
      # @return [Hash<String, Array<Elements::ThreadedComment>>]
      # @api public
      attr_reader :threaded_comments_by_ref #: Hash[String, Array[Elements::ThreadedComment]]

      # Access a cell by reference or 0-based coordinates.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::Cell, nil]
      # @api public
      # Returns the formatted string representation of a cell's value.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [String, nil]
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> String?
      def formatted_value(ref_or_row, col = nil)
        self[ref_or_row, col]&.formatted_value
      end

      # Returns a new Worksheet with attributes replaced (Data-like behavior).
      # A new name or new rows are validated again unless +errors:+ is given.
      # A page setup with a new number of pages or a new scale sets +fit_to_page+ of the sheet properties
      # to the one that is new, unless +sheet_properties:+ is given.
      # New hyperlinks, comments, or threaded comments are given to the cells too, unless +rows:+ is given.
      #
      # An object or a Hash is written as it is given, without what the builder method of the same name
      # adds: a data validation refuses other values only with +show_error_message: true+ or the text of an error, and a
      # +default_row_height+ of +sheet_format+ is used only with +custom_height: true+.
      #
      # @param changes [Hash]
      # @return [Worksheet]
      # @raise [ArgumentError] If a key is not an attribute of the worksheet.
      # @api public
      #: (**untyped) -> Elements::Worksheet
      def with(**changes)
        changes = RenamedAttributes.held(self.class, changes)
        Deprecation.warn(ROW_ITERATION_ATTRIBUTES_MESSAGE) if ROW_ITERATION_OPTIONS.any? { |name| changes.key?(name) }
        current = { **to_h, unmapped_data: unmapped_data, errors: errors }
        # New rows can cover another range, so the dimension is computed again unless it is given.
        current[:dimension] = nil if changes.key?(:rows)
        # to_h has the last selection of a sheet that was read from a file.
        current[:selections] = @selections unless changes.key?(:selection) || changes.key?(:selections) || @selection.is_a?(Array)
        current.delete(:selection) if current.key?(:selections) || changes.key?(:selections)
        if (changes.key?(:freeze_pane) || changes.key?(:split_pane)) && !changes.key?(:selection) && !changes.key?(:selections)
          current.delete(:selection)
          panes = { freeze_pane: freeze_pane, split_pane: split_pane, **changes }
          current[:selections] = DslHelpers.selections_in_panes(selections, panes[:freeze_pane], panes[:split_pane])
        end
        current[:errors] = nil if changes.key?(:name) || changes.key?(:rows)
        # A key that is not an attribute reaches the constructor, which raises ArgumentError for it.
        sheet = self.class.new(**current, **scaled_by_page_setup(changes))
        !changes.key?(:rows) && CELL_ATTRIBUTES.any? { |name| changes.key?(name) } ? sheet.send(:with_linked_cells) : sheet
      end

      # What a worksheet holds that its cells show too.
      CELL_ATTRIBUTES = %i[hyperlinks comments threaded_comments].freeze
      private_constant :CELL_ATTRIBUTES

      # Returns the worksheet with cells that show its hyperlinks and comments, as those of a file do.
      #: () -> Elements::Worksheet
      def with_linked_cells
        changed = false
        linked = rows.map do |row|
          cells = row.cells.map do |cell|
            shown = { hyperlink: hyperlinks[cell.ref], comment: comments_by_ref[cell.ref], threaded_comments: threaded_comments_by_ref[cell.ref] || EMPTY_ARRAY }
            shown.all? { |name, value| cell.public_send(name) == value } ? cell : cell.with(**shown)
          end
          next row if cells.zip(row.cells).all? { |new_cell, cell| new_cell.equal?(cell) }

          changed = true
          row.with(cells: cells)
        end
        changed ? self.class.new(**to_h.except(:selection), selections: selections, unmapped_data: unmapped_data, errors: errors, rows: linked) : self
      end
      private :with_linked_cells

      # Returns +changes+ with the sheet properties that make Excel use the scaling of a new page
      # setup. It uses the number of pages with +fit_to_page+ and the scale without it, and a new
      # value for one of them had no effect where the sheet uses the other.
      #: (Hash[Symbol, untyped] changes) -> Hash[Symbol, untyped]
      def scaled_by_page_setup(changes)
        return changes if changes[:page_setup].nil? || changes.key?(:sheet_properties)

        setup = self.class.element(PageSetup, changes[:page_setup])
        changed = %i[fit_to_width fit_to_height scale].reject { |name| [nil, page_setup&.public_send(name)].include?(setup.public_send(name)) }
        fit = changed.intersect?(%i[fit_to_width fit_to_height])
        return changes if changed.empty? || fit == fit_to_page?

        { **changes, page_setup: setup, sheet_properties: sheet_properties.with(fit_to_page: fit) }
      end
      private :scaled_by_page_setup

      # The name that version 0.4.0 gives the calculation properties, with the attribute that holds them.
      RENAMED_ATTRIBUTES = { sheet_calculation_properties: :sheet_calc_properties }.freeze
      private_constant :RENAMED_ATTRIBUTES

      # Support pattern matching. A pattern that asks for +sheet_calculation_properties+ or
      # +selections+ is given them under that name beside the attributes of {#to_h}.
      #: (Array[Symbol]?) -> Hash[Symbol, untyped]
      def deconstruct_keys(keys)
        attributes = { **to_h, unmapped_data: unmapped_data, errors: errors, dimension: dimension, code_name: code_name }
        attributes[:selections] = @selections if keys&.include?(:selections)
        attributes[:sheet_calculation_properties] = @sheet_calc_pr if keys&.include?(:sheet_calculation_properties)
        attributes.freeze
      end

      ROW_ITERATION_OPTIONS = %i[trim_empty_rows pad_empty_rows pad_empty_cells].freeze
      private_constant :ROW_ITERATION_OPTIONS
      ROW_ATTRIBUTES = %i[@rows].freeze
      private_constant :ROW_ATTRIBUTES

      ROW_ITERATION_ATTRIBUTES_MESSAGE =
        "Elements::Worksheet stops keeping trim_empty_rows, pad_empty_rows, and pad_empty_cells in 0.4.0, where passing them to new or with raises ArgumentError; " \
        "pass them to each, each_row, each_cell, or each_row_values."
      private_constant :ROW_ITERATION_ATTRIBUTES_MESSAGE

      EQUALITY_ATTRIBUTES = %i[
        name rows columns charts conditional_formats data_validations
        state hyperlinks comments threaded_comments merged_cells auto_filter tables shapes freeze_pane
        page_setup page_margins header_footer print_options sheet_protection sheet_view
        sheet_properties sheet_format row_breaks column_breaks protected_ranges
        cell_watches ignored_errors phonetic_properties selections sheet_calculation_properties background_image
        images print_area print_titles sparkline_groups pivot_tables split_pane filter_columns sort_state header_footer_images unmapped_data
      ].freeze
      private_constant :EQUALITY_ATTRIBUTES

      # Returns true if +other+ is a worksheet with equal (`==`) content. The styles that the cells
      # refer to, which belong to the workbook, and the options of iterating over the rows are not compared.
      #: (untyped other) -> bool
      def ==(other)
        case other
        when Worksheet then EQUALITY_ATTRIBUTES.all? { |name| public_send(name) == other.public_send(name) }
        else false
        end
      end

      # Compares the same attributes as {#==} as Hash keys are compared: 1 and 1.0 are different keys.
      #: (untyped other) -> bool
      def eql?(other)
        case other
        when Worksheet then EQUALITY_ATTRIBUTES.all? { |name| public_send(name).eql?(other.public_send(name)) }
        else false
        end
      end

      # Computes hash code based on worksheet attributes.
      #
      # @return [Integer]
      #: () -> Integer
      def hash
        EQUALITY_ATTRIBUTES.map { |name| public_send(name) }.hash
      end

      FORBIDDEN_NAME_CHARS = %r{[\\/?*\[\]:]|[\x00-\x08\x0B\x0C\x0E-\x1F]}
      private_constant :FORBIDDEN_NAME_CHARS

      # Returns value when it is already a klass, and otherwise builds a klass from value's keywords
      # (nil builds a klass with its defaults).
      #
      # @param klass [Class] The element class.
      # @param value [Object, Hash] An element or the keywords for one.
      # @return [Object]
      # @api private
      #: (untyped klass, untyped value) -> untyped
      def self.element(klass, value)
        case value
        when klass then value
        else
          raise ArgumentError, "expected a #{klass} or a Hash of its attributes (got #{value.inspect})" unless value.nil? || value.respond_to?(:to_hash)

          klass.new(**DslHelpers.hashed_protection(klass, value))
        end
      end

      # Like {element}, but nil stays nil.
      #
      # @param klass [Class] The element class.
      # @param value [Object, Hash, nil] An element, the keywords for one, or nil.
      # @return [Object, nil]
      # @api private
      #: (untyped klass, untyped value) -> untyped
      def self.optional_element(klass, value)
        element(klass, value) unless value.nil?
      end

      # Returns a frozen Array with {element} applied to each value; nil gives an empty Array.
      #
      # @param klass [Class] The element class.
      # @param values [Array, nil] Elements or the keywords for them.
      # @return [Array]
      # @api private
      #: (untyped klass, Array[untyped]? values) -> Array[untyped]
      def self.elements_of(klass, values)
        raise ArgumentError, "expected an Array of #{klass} objects or Hashes (got #{values.inspect})" unless values.nil? || values.respond_to?(:to_ary)

        (values || []).map { |value| element(klass, value) }.freeze
      end

      # Returns the given list of parts of a sheet, or an empty Array for nil.
      #
      # @param name [Symbol] The attribute, for the message.
      # @param values [Array, nil]
      # @return [Array]
      # @raise [ArgumentError] If values is a single object.
      # @api private
      #: (Symbol name, untyped values) -> untyped
      def self.list(name, values)
        raise ArgumentError, "#{name} must be an Array (got #{values.inspect})" if values.is_a?(Hash) || !values.respond_to?(:to_a)

        values || []
      end

      # Returns the given list with its Hashes turned into elements. Other objects are held as they are,
      # and reported by {Workbook#errors}.
      #
      # @param name [Symbol] The attribute, for the message.
      # @param klass [Class] The element class.
      # @param values [Array, nil]
      # @return [Array]
      # @raise [ArgumentError] If values is a single object.
      # @api private
      #: (Symbol name, untyped klass, untyped values) -> untyped
      def self.with_elements(name, klass, values)
        entries = list(name, values)
        return entries unless entries.any?(Hash)

        entries.map { |entry| entry.is_a?(Hash) ? klass.new(**entry) : entry }
      end

      # @api private
      #: () -> Regexp
      def self.forbidden_name_chars
        FORBIDDEN_NAME_CHARS
      end

      # Returns whether the worksheet name is valid according to OOXML specifications (1..31 chars, no forbidden chars).
      #
      # @param name [Object]
      # @return [Boolean]
      #: (untyped name) -> bool
      def self.valid_name?(name)
        case name
        when String
          !name.empty? && Ooxml::Utils.utf16_length(name) <= 31 && !name.match?(FORBIDDEN_NAME_CHARS) && !name.start_with?("'") && !name.end_with?("'") && !name.casecmp?("History")
        else
          false
        end
      end

      # Validates worksheet name and rows against OOXML limits.
      #
      # @param name [String]
      # @param rows [Array<Elements::Row>]
      # @return [Array<Elements::ValidationError>] List of errors.
      # @api private
      #: (untyped name, untyped rows) -> Array[Elements::ValidationError]
      def self.validate(name, rows)
        errs = []
        if !name.is_a?(String) || name.empty?
          errs << ValidationError.new(message: "worksheet name must be a non-empty String (got #{name.inspect})")
        elsif !Ooxml::Utils.utf8_text(name).valid_encoding?
          errs << ValidationError.new(message: "worksheet name has bytes that are no characters in UTF-8 (got #{name.inspect})")
        else
          errs << ValidationError.new(message: "worksheet name cannot exceed 31 characters, counted in UTF-16 code units (got #{Ooxml::Utils.utf16_length(name)})") if Ooxml::Utils.utf16_length(name) > 31
          errs << ValidationError.new(message: "worksheet name cannot contain \\, /, ?, *, [, ], or :") if name.match?(FORBIDDEN_NAME_CHARS)
          errs << ValidationError.new(message: "worksheet name cannot start or end with an apostrophe") if name.start_with?("'") || name.end_with?("'")
          errs << ValidationError.new(message: "worksheet name 'History' is reserved by Excel") if name.casecmp?("History")
        end
        if rows.is_a?(Array)
          # Workbook#errors reports the objects that are no rows.
          dups = rows.grep(Row).map(&:index).tally.select { |_index, count| count > 1 }.keys
          errs << ValidationError.new(message: "duplicate row index: #{dups.join(", ")} — row indices within a sheet must be unique") unless dups.empty?
        else
          errs << ValidationError.new(message: "rows must be an Array (got #{rows.class})")
        end
        errs
      end

      # Returns a Hash mapping public worksheet attributes to their values (excluding internal `:errors` and `:unmapped_data`).
      # Overrides `Enumerable#to_h` to match other Elements value objects.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        {
          name: @name, rows: @rows, columns: @columns, charts: @charts,
          data_validations: @data_validations, conditional_formats: @conditional_formats,
          state: @state, hyperlinks: @hyperlinks, comments: @comments,
          images: @images, styles: @styles, date1904: @date1904,
          dimension: @dimension, trim_empty_rows: @trim_empty_rows,
          pad_empty_rows: @pad_empty_rows, pad_empty_cells: @pad_empty_cells,
          print_area: @print_area, print_titles: @print_titles,
          sparkline_groups: @sparkline_groups, merged_cells: @merged_cells,
          auto_filter: @auto_filter, tables: @tables, shapes: @shapes,
          freeze_pane: @freeze_pane, page_setup: @page_setup,
          page_margins: @page_margins, header_footer: @header_footer,
          print_options: @print_options, sheet_protection: @sheet_protection,
          sheet_view: @sheet_view, sheet_properties: @sheet_properties,
          sheet_format: @sheet_format, row_breaks: @row_breaks,
          column_breaks: @column_breaks, protected_ranges: @protected_ranges,
          cell_watches: @cell_watches, ignored_errors: @ignored_errors,
          phonetic_properties: @phonetic_properties, selection: @selection,
          sheet_calc_properties: @sheet_calc_pr,
          background_image: @background_image, threaded_comments: @threaded_comments,
          pivot_tables: @pivot_tables, split_pane: @split_pane,
          filter_columns: @filter_columns, sort_state: @sort_state,
          header_footer_images: @header_footer_images
        }.freeze
      end

      private

      #: () -> Hash[String, untyped]
      def comments_by_cell
        @comments.each_with_object({}) do |comment, lookup|
          lookup[comment.ref.to_s.upcase] = comment if comment.ref
        end
      end

      #: () -> Hash[String, Array[untyped]]
      def threaded_comments_by_cell
        @threaded_comments.each_with_object({}) do |comment, lookup|
          (lookup[comment.ref.to_s.upcase] ||= []) << comment if comment.ref
        end
      end

      #: () -> String?
      def compute_dimension
        filled = rows.reject { |row| row.cells.empty? }
        return if filled.empty?

        columns = filled.flat_map { |row| row.map(&:column_index) }
        DslHelpers.area_ref(columns.minmax, filled.map(&:index).minmax).freeze
      end
    end
  end
end
