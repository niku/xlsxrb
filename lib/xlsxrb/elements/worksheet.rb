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
      # Validation error messages recorded for this worksheet.
      attr_reader :errors #: Array[String]
      # Sheet visibility state (:visible, :hidden, or :very_hidden).
      attr_reader :state #: (Symbol | String)
      # Hyperlinks keyed by uppercase cell reference (e.g. "A1").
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
      # Active cell and range selection in the sheet view, or nil.
      attr_reader :selection #: (Elements::Selection | Array[Elements::Selection])?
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
        [name, rows, columns]
      end

      # Returns worksheet calculation properties (<sheetCalcPr>), or nil if none configured.
      #
      # @return [Elements::SheetCalcProperties, nil]
      # @api public
      #: () -> Elements::SheetCalcProperties?
      def sheet_calc_properties
        @sheet_calc_pr
      end

      # @param name [String] The worksheet name (max 31 characters).
      # @param rows [Array<Elements::Row>] Rows in the sheet.
      # @param columns [Array<Elements::Column>] Column definitions.
      # @param charts [Array<Hash>] Charts in the sheet.
      # @param conditional_formats [Array<Hash, Elements::ConditionalFormat>] Conditional formatting rules.
      # @param data_validations [Array<Hash>] Data validation rules.
      # @param unmapped_data [Hash] Additional metadata for round-tripping.
      # @param errors [Array<String>, nil] Validation errors.
      # @param state [Symbol] Sheet visibility state (:visible, :hidden, or :very_hidden).
      # @param hyperlinks [Hash{String => Hash}] Hyperlink mappings by cell reference.
      # @param comments [Array<Hash>] Comments and notes in the sheet.
      # @param images [Array<Elements::Image>] Embedded images in the sheet.
      # @param styles [Hash, nil] Optional parsed styles hash.
      # @param dimension [String, nil] Sheet dimension reference string (e.g. "A1:Z50000").
      # @param trim_empty_rows [Boolean] Whether to omit trailing empty rows during iteration.
      # @param pad_empty_rows [Boolean] Whether to yield empty rows for skipped row numbers.
      # @param pad_empty_cells [Boolean] Whether to pad missing cells within rows.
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
      # @param sheet_calc_properties [Hash, nil] Worksheet calculation properties.
      # @param background_image [Hash, nil] Worksheet background image specification.
      # @param threaded_comments [Array<Hash>] Threaded comments in the sheet.
      #: (name: String?, ?rows: Array[Elements::Row], ?columns: Array[Elements::Column], ?charts: Array[untyped], ?data_validations: Array[untyped], ?unmapped_data: Hash[untyped, untyped], ?errors: Array[String]?, ?conditional_formats: Array[untyped]?, ?state: (Symbol | String), ?hyperlinks: Hash[String, untyped], ?comments: Array[untyped], ?images: Array[Elements::Image], ?styles: (Elements::Styles | Hash[untyped, untyped])?, ?date1904: bool, ?dimension: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?print_area: String?, ?print_titles: untyped, ?sparkline_groups: Array[untyped], ?merged_cells: Array[String], ?auto_filter: String?, ?tables: Array[untyped], ?shapes: Array[untyped], ?freeze_pane: untyped, ?page_setup: untyped, ?page_margins: untyped, ?header_footer: untyped, ?print_options: untyped, ?sheet_protection: untyped, ?sheet_view: untyped, ?sheet_properties: untyped, ?sheet_format: untyped, ?row_breaks: Array[untyped], ?column_breaks: Array[untyped]?, ?protected_ranges: Array[untyped], ?cell_watches: Array[String], ?ignored_errors: Array[untyped], ?phonetic_properties: untyped, ?selection: untyped, ?sheet_calc_properties: untyped, ?background_image: untyped, ?threaded_comments: Array[untyped], ?pivot_tables: Array[untyped]?, ?split_pane: untyped, ?filter_columns: Hash[Integer, untyped]?, ?sort_state: untyped, ?header_footer_images: Array[untyped]?) -> void
      def initialize(name:, rows: [], columns: [], charts: [], data_validations: [], unmapped_data: {}, errors: nil, conditional_formats: nil, state: :visible, hyperlinks: {}, comments: [], images: [], styles: nil, date1904: false, dimension: nil, trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, print_area: nil, print_titles: nil, sparkline_groups: [], merged_cells: [], auto_filter: nil, tables: [], shapes: [], freeze_pane: nil, page_setup: {}, page_margins: nil, header_footer: {}, print_options: {}, sheet_protection: nil, sheet_view: {}, sheet_properties: {}, sheet_format: {}, row_breaks: [], column_breaks: nil, protected_ranges: [], cell_watches: [], ignored_errors: [], phonetic_properties: nil, selection: nil, sheet_calc_properties: nil, background_image: nil, threaded_comments: [], pivot_tables: nil, split_pane: nil, filter_columns: nil, sort_state: nil, header_footer_images: nil)
        @name = name
        @rows = (rows || []).freeze
        @columns = (columns || []).freeze
        @charts = (charts || []).map { |c| c.is_a?(Elements::Chart) ? c : Elements::Chart.new(**c) }.freeze
        cf = (conditional_formats || []).map do |c|
          if c.is_a?(Hash)
            Elements::ConditionalFormat.new(**c)
          else
            c
          end
        end
        @conditional_formats = cf.freeze
        @data_validations = (data_validations || []).map { |dv| dv.is_a?(Elements::DataValidation) ? dv : Elements::DataValidation.new(**dv) }.freeze
        @unmapped_data = (unmapped_data || {}).freeze
        computed_errors = errors || self.class.validate(@name, @rows)
        @errors = computed_errors.freeze
        @state = Enums.from_xml(:sheet_state, state || :visible)
        @hyperlinks = (hyperlinks || {}).to_h do |ref, hl|
          hl_obj = case hl
                   when Hash
                     Elements::Hyperlink.new(**hl)
                   when String
                     Elements::Hyperlink.new(url: hl)
                   else
                     hl
                   end
          [ref.to_s, hl_obj]
        end.freeze
        @comments = (comments || []).map { |c| c.is_a?(Elements::Comment) ? c : Elements::Comment.new(**c) }.freeze
        @images = (images || []).freeze
        @styles = styles
        @date1904 = date1904 ? true : false
        @dimension = dimension
        @print_area = print_area
        @print_titles = if print_titles.nil?
                          nil
                        elsif print_titles.is_a?(Elements::PrintTitles)
                          print_titles
                        else
                          pt_cols = print_titles[:columns] || print_titles[:cols]
                          Elements::PrintTitles.new(rows: print_titles[:rows], columns: pt_cols)
                        end
        @sparkline_groups = (sparkline_groups || []).map do |sg|
          if sg.is_a?(Hash)
            sls = (sg[:sparklines] || []).map do |s|
              if s.is_a?(Hash)
                sqref = s[:sqref] || s[:location_ref] || s[:location]
                formula = s[:formula] || s[:data_ref] || s[:f] || s[:data]
                Elements::Sparkline.new(sqref: sqref&.to_s, formula: formula&.to_s)
              elsif s.is_a?(Elements::Sparkline)
                s
              else
                Elements::Sparkline.new(sqref: s.to_s)
              end
            end
            Elements::SparklineGroup.new(**sg, sparklines: sls)
          else
            sg
          end
        end.freeze
        @trim_empty_rows = trim_empty_rows ? true : false
        @pad_empty_rows = pad_empty_rows ? true : false
        @pad_empty_cells = pad_empty_cells ? true : false
        @threaded_comments = (threaded_comments || []).map { |tc| tc.is_a?(Elements::ThreadedComment) ? tc : Elements::ThreadedComment.new(**tc) }.freeze
        @merged_cells = (merged_cells || []).freeze
        @auto_filter = auto_filter
        @tables = (tables || []).map do |tb|
          if tb.is_a?(Hash)
            cols = (tb[:columns] || []).each_with_index.map do |col, idx|
              if col.is_a?(Hash)
                Elements::TableColumn.new(**col)
              elsif col.is_a?(Elements::TableColumn)
                col
              else
                Elements::TableColumn.new(name: col.to_s, id: idx + 1)
              end
            end
            si = tb[:style_info] || Elements::Table.style_info_from(tb)
            si = Elements::TableStyleInfo.new(**si) if si.is_a?(Hash)
            Elements::Table.new(**tb, columns: cols, style_info: si)
          else
            tb
          end
        end.freeze
        @shapes = (shapes || []).map { |s| s.is_a?(Elements::Shape) ? s : Elements::Shape.new(**s) }.freeze
        @freeze_pane = if freeze_pane.nil?
                         nil
                       elsif freeze_pane.is_a?(Elements::FreezePane)
                         freeze_pane
                       else
                         Elements::FreezePane.new(**freeze_pane)
                       end
        ps = page_setup || {}
        @page_setup = ps.is_a?(Elements::PageSetup) ? ps : Elements::PageSetup.new(**ps)
        @page_margins = if page_margins.nil?
                          nil
                        elsif page_margins.is_a?(Elements::PageMargins)
                          page_margins
                        else
                          Elements::PageMargins.new(**page_margins)
                        end
        hf = header_footer || {}
        @header_footer = hf.is_a?(Elements::HeaderFooter) ? hf : Elements::HeaderFooter.new(**hf)
        po = print_options || {}
        @print_options = po.is_a?(Elements::PrintOptions) ? po : Elements::PrintOptions.new(**po)
        @sheet_protection = if sheet_protection.nil?
                              nil
                            elsif sheet_protection.is_a?(Elements::SheetProtection)
                              sheet_protection
                            else
                              Elements::SheetProtection.new(**sheet_protection)
                            end
        sv = sheet_view || {}
        @sheet_view = sv.is_a?(Elements::SheetView) ? sv : Elements::SheetView.new(**sv)
        sp = sheet_properties || {}
        @sheet_properties = if sp.is_a?(Elements::SheetProperties)
                              sp
                            else
                              Elements::SheetProperties.new(**Elements::Color.fold_tab_color(sp))
                            end
        sf = sheet_format || @unmapped_data[:sheet_format] || {}
        @sheet_format = sf.is_a?(Elements::SheetFormat) ? sf : Elements::SheetFormat.new(**sf)
        @row_breaks = (row_breaks || []).map do |brk|
          if brk.is_a?(Elements::PageBreak)
            brk
          elsif brk.is_a?(Hash)
            Elements::PageBreak.new(**brk)
          else
            Elements::PageBreak.new(id: brk.to_i, max: 16_383, manual: true)
          end
        end.freeze
        raw_col_breaks = column_breaks || []
        breaks = raw_col_breaks.map do |brk|
          if brk.is_a?(Elements::PageBreak)
            brk
          elsif brk.is_a?(Hash)
            Elements::PageBreak.new(**brk)
          else
            col_id = Elements::Cell._column_index(brk)
            Elements::PageBreak.new(id: col_id, max: 1_048_575, manual: true)
          end
        end.freeze
        @column_breaks = breaks
        pr = protected_ranges || @unmapped_data[:protected_ranges] || []
        @protected_ranges = pr.map { |r| r.is_a?(Elements::ProtectedRange) ? r : Elements::ProtectedRange.new(**r) }.freeze
        @cell_watches = (cell_watches || @unmapped_data[:cell_watches] || []).freeze
        ie = ignored_errors || @unmapped_data[:ignored_errors] || []
        @ignored_errors = ie.map { |r| r.is_a?(Elements::IgnoredError) ? r : Elements::IgnoredError.new(**r) }.freeze
        pp = phonetic_properties || @unmapped_data[:phonetic_properties]
        @phonetic_properties = if pp.nil?
                                 nil
                               elsif pp.is_a?(Elements::PhoneticProperties)
                                 pp
                               else
                                 Elements::PhoneticProperties.new(**pp)
                               end
        @selection = if selection.nil?
                       nil
                     elsif selection.is_a?(Elements::Selection)
                       selection
                     elsif selection.is_a?(Array)
                       selection.map { |s| s.is_a?(Elements::Selection) ? s : Elements::Selection.new(**s) }
                     else
                       Elements::Selection.new(**selection)
                     end
        calc = sheet_calc_properties || @unmapped_data[:sheet_calc_properties] || @unmapped_data[:sheet_calc_pr]
        @sheet_calc_pr = if calc.nil?
                           nil
                         elsif calc.is_a?(Elements::SheetCalcProperties)
                           calc
                         else
                           Elements::SheetCalcProperties.new(**calc)
                         end
        bg = background_image || @unmapped_data[:background_image]
        @background_image = if bg.nil?
                              nil
                            elsif bg.is_a?(Elements::BackgroundImage)
                              bg
                            else
                              Elements::BackgroundImage.new(**bg)
                            end
        pt = pivot_tables || @unmapped_data[:pivot_tables] || []
        @pivot_tables = pt.map { |r| r.is_a?(Elements::PivotTable) ? r : Elements::PivotTable.new(**r) }.freeze
        sp = split_pane || @unmapped_data[:split_pane]
        @split_pane = if sp.nil?
                        nil
                      elsif sp.is_a?(Elements::SplitPane)
                        sp
                      else
                        Elements::SplitPane.new(**sp)
                      end
        fc = filter_columns || @unmapped_data[:filter_columns] || {}
        @filter_columns = fc.to_h do |k, v|
          column_id = k.to_i
          val = case v
                when Elements::FilterColumn
                  v
                when Hash
                  Elements::FilterColumn.from_spec(column_id, v)
                when Array
                  Elements::FilterColumn.new(column_id: column_id, filters: v)
                else
                  Elements::FilterColumn.new(column_id: column_id, filters: [v.to_s])
                end
          [column_id, val]
        end.freeze
        st = sort_state || @unmapped_data[:sort_state]
        @sort_state = if st.nil?
                        nil
                      elsif st.is_a?(Elements::SortState)
                        st
                      else
                        Elements::SortState.new(**st)
                      end
        hfi = header_footer_images || @unmapped_data[:header_footer_images] || []
        @header_footer_images = hfi.map { |r| r.is_a?(Elements::HeaderFooterImage) ? r : Elements::HeaderFooterImage.new(**r) }.freeze
      end

      # Returns whether trailing empty rows are omitted during iteration.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def trim_empty_rows?
        @trim_empty_rows
      end

      # Returns whether empty rows are yielded for skipped row numbers during iteration.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pad_empty_rows?
        @pad_empty_rows
      end

      # Returns whether missing cells within rows are padded during iteration.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pad_empty_cells?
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
        @dimension ||= compute_dimension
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
      def full_calc_on_load?
        @sheet_calc_pr&.full_calc_on_load? || false
      end

      # Returns the outline and grouping properties of the worksheet, or an empty hash if none configured.
      #
      # @return [Hash]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def outline_properties
        props = sheet_properties
        props = props.to_h if props.is_a?(Elements::MetadataRecord)
        return props[:outline_properties] if props[:outline_properties]

        res = {}
        res[:summary_below] = props[:summary_below] unless props[:summary_below].nil?
        res[:summary_right] = props[:summary_right] unless props[:summary_right].nil?
        res[:show_outline_symbols] = props[:show_outline_symbols] unless props[:show_outline_symbols].nil?
        res[:apply_styles] = props[:apply_styles] unless props[:apply_styles].nil?
        res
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
      def each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
        return to_enum(:each_row, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block

        trim = if trim_empty_rows.nil?
                 @trim_empty_rows
               else
                 (trim_empty_rows ? true : false)
               end
        pad_rows = if pad_empty_rows.nil?
                     @pad_empty_rows
                   else
                     (pad_empty_rows ? true : false)
                   end
        pad_cells = if pad_empty_cells.nil?
                      @pad_empty_cells
                    else
                      (pad_empty_cells ? true : false)
                    end

        row_consumer = if trim
                         pending_empty = []
                         lambda do |row|
                           if row.empty?
                             pending_empty << row
                           else
                             pending_empty.each(&block)
                             pending_empty.clear
                             block.call(row)
                           end
                         end
                       else
                         block
                       end

        if pad_rows
          current_expected_idx = 0
          inner_consumer = row_consumer
          row_consumer = lambda do |row|
            while current_expected_idx < row.index
              empty_row = Row.new(index: current_expected_idx)
              inner_consumer.call(pad_cells ? empty_row.padded : empty_row)
              current_expected_idx += 1
            end
            inner_consumer.call(row)
            current_expected_idx = row.index + 1
          end
        end

        rows.each do |row|
          row_to_yield = pad_cells ? row.padded : row
          row_consumer.call(row_to_yield)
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
        ref = if col
                c_idx = col.is_a?(Integer) ? col : Cell._column_index(col)
                "#{Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
              else
                ref_or_row.to_s.upcase
              end
        images.select { |img| img.ref == ref }
      end

      # Returns whether the worksheet is valid according to OOXML specifications.
      #
      # @return [Boolean]
      #: () -> bool
      def valid?
        errors.empty?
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

      # Returns hyperlink metadata for the given cell reference, or nil.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::Hyperlink, nil]
      # @api public
      #: (String | Symbol | Integer | nil ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Hyperlink?
      def hyperlink(ref_or_row, col = nil)
        ref = if col
                c_idx = Cell._column_index(col)
                "#{Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
              else
                ref_or_row.to_s.upcase
              end
        @hyperlinks[ref]
      end

      # Returns comment metadata for the given cell reference, or nil.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::Comment, nil]
      # @api public
      #: (String | Symbol | Integer | nil ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Comment?
      def comment(ref_or_row, col = nil)
        ref = if col
                c_idx = Cell._column_index(col)
                "#{Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
              else
                ref_or_row.to_s.upcase
              end
        comments_by_ref[ref]
      end

      # Returns comments indexed by cell reference.
      #
      # @return [Hash<String, Elements::Comment>]
      # @api public
      #: () -> Hash[String, Elements::Comment]
      def comments_by_ref
        @comments_by_ref ||= @comments.each_with_object({}) do |c, acc|
          r = c.respond_to?(:ref) ? c.ref : (c[:ref] || c[:cell])
          acc[r.to_s.upcase] = c if r
        end
      end

      # Returns the root threaded comment for the given cell reference, or nil.
      #
      # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
      # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
      # @return [Elements::ThreadedComment, nil]
      # @api public
      #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::ThreadedComment?
      def threaded_comment(ref_or_row, col = nil)
        ref = if col
                c_idx = col.is_a?(Integer) ? col : Cell._column_index(col)
                "#{Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
              else
                ref_or_row.to_s.upcase
              end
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
        ref = if col
                c_idx = col.is_a?(Integer) ? col : Cell._column_index(col)
                "#{Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
              else
                ref_or_row.to_s.upcase
              end
        threaded_comments_by_ref[ref] || []
      end

      # Returns threaded comments indexed by cell reference.
      #
      # @return [Hash<String, Array<Elements::ThreadedComment>>]
      # @api public
      #: () -> Hash[String, Array[Elements::ThreadedComment]]
      def threaded_comments_by_ref
        @threaded_comments_by_ref ||= @threaded_comments.each_with_object({}) do |c, acc|
          r = c.respond_to?(:ref) ? c.ref : (c[:ref] || c[:cell])
          (acc[r.to_s.upcase] ||= []) << c if r
        end
      end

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
      #
      # @param changes [Hash]
      # @return [Worksheet]
      # @api public
      #: (**untyped) -> Elements::Worksheet
      def with(**changes)
        new_name = changes.key?(:name) ? changes[:name] : name
        new_rows = changes.key?(:rows) ? changes[:rows] : rows
        new_cols = changes.key?(:columns) ? changes[:columns] : columns
        new_charts = changes.key?(:charts) ? changes[:charts] : charts
        new_cf = changes.key?(:conditional_formats) ? changes[:conditional_formats] : conditional_formats
        new_dv = changes.key?(:data_validations) ? changes[:data_validations] : data_validations
        new_unmapped = changes.key?(:unmapped_data) ? changes[:unmapped_data] : unmapped_data
        new_errors = changes.key?(:errors) ? changes[:errors] : errors
        new_state = changes.key?(:state) ? changes[:state] : state
        new_hyperlinks = changes.key?(:hyperlinks) ? changes[:hyperlinks] : hyperlinks
        new_comments = changes.key?(:comments) ? changes[:comments] : comments
        new_styles = changes.key?(:styles) ? changes[:styles] : styles
        new_date1904 = changes.key?(:date1904) ? changes[:date1904] : date1904?
        new_dim = if changes.key?(:dimension)
                    changes[:dimension]
                  else
                    (changes.key?(:rows) ? nil : @dimension)
                  end
        new_print_area = changes.key?(:print_area) ? changes[:print_area] : print_area
        new_print_titles = changes.key?(:print_titles) ? changes[:print_titles] : print_titles
        new_sparklines = changes.key?(:sparkline_groups) ? changes[:sparkline_groups] : sparkline_groups
        new_trim = changes.key?(:trim_empty_rows) ? changes[:trim_empty_rows] : @trim_empty_rows
        new_pad_rows = changes.key?(:pad_empty_rows) ? changes[:pad_empty_rows] : @pad_empty_rows
        new_pad_cells = changes.key?(:pad_empty_cells) ? changes[:pad_empty_cells] : @pad_empty_cells
        new_images = changes.key?(:images) ? changes[:images] : images
        new_merged = changes.key?(:merged_cells) ? changes[:merged_cells] : merged_cells
        new_auto_filter = changes.key?(:auto_filter) ? changes[:auto_filter] : auto_filter
        new_tables = changes.key?(:tables) ? changes[:tables] : tables
        new_shapes = changes.key?(:shapes) ? changes[:shapes] : shapes
        new_freeze_pane = changes.key?(:freeze_pane) ? changes[:freeze_pane] : freeze_pane
        new_split_pane = changes.key?(:split_pane) ? changes[:split_pane] : split_pane
        new_pivot_tables = changes.key?(:pivot_tables) ? changes[:pivot_tables] : pivot_tables
        new_filter_columns = changes.key?(:filter_columns) ? changes[:filter_columns] : filter_columns
        new_sort_state = changes.key?(:sort_state) ? changes[:sort_state] : sort_state
        new_header_footer_images = changes.key?(:header_footer_images) ? changes[:header_footer_images] : header_footer_images
        new_page_setup = changes.key?(:page_setup) ? changes[:page_setup] : page_setup
        new_page_margins = changes.key?(:page_margins) ? changes[:page_margins] : page_margins
        new_header_footer = changes.key?(:header_footer) ? changes[:header_footer] : header_footer
        new_print_options = changes.key?(:print_options) ? changes[:print_options] : print_options
        new_sheet_protection = changes.key?(:sheet_protection) ? changes[:sheet_protection] : sheet_protection
        new_sheet_view = changes.key?(:sheet_view) ? changes[:sheet_view] : sheet_view
        new_sheet_properties = changes.key?(:sheet_properties) ? changes[:sheet_properties] : sheet_properties
        new_sheet_format = changes.key?(:sheet_format) ? changes[:sheet_format] : sheet_format
        new_row_breaks = changes.key?(:row_breaks) ? changes[:row_breaks] : row_breaks
        new_col_breaks = changes.key?(:column_breaks) ? changes[:column_breaks] : @column_breaks
        new_protected_ranges = changes.key?(:protected_ranges) ? changes[:protected_ranges] : protected_ranges
        new_cell_watches = changes.key?(:cell_watches) ? changes[:cell_watches] : cell_watches
        new_ignored_errors = changes.key?(:ignored_errors) ? changes[:ignored_errors] : ignored_errors
        new_phonetic_properties = changes.key?(:phonetic_properties) ? changes[:phonetic_properties] : phonetic_properties
        new_selection = changes.key?(:selection) ? changes[:selection] : selection
        new_sheet_calc_properties = changes.key?(:sheet_calc_properties) ? changes[:sheet_calc_properties] : @sheet_calc_pr
        new_background_image = changes.key?(:background_image) ? changes[:background_image] : background_image
        new_threaded_comments = changes.key?(:threaded_comments) ? changes[:threaded_comments] : threaded_comments

        self.class.new(
          name: new_name,
          rows: new_rows,
          columns: new_cols,
          charts: new_charts,
          conditional_formats: new_cf,
          data_validations: new_dv,
          unmapped_data: new_unmapped,
          errors: new_errors,
          state: new_state,
          hyperlinks: new_hyperlinks,
          comments: new_comments,
          images: new_images,
          styles: new_styles,
          date1904: new_date1904,
          dimension: new_dim,
          print_area: new_print_area,
          print_titles: new_print_titles,
          sparkline_groups: new_sparklines,
          trim_empty_rows: new_trim,
          pad_empty_rows: new_pad_rows,
          pad_empty_cells: new_pad_cells,
          merged_cells: new_merged,
          auto_filter: new_auto_filter,
          tables: new_tables,
          shapes: new_shapes,
          freeze_pane: new_freeze_pane,
          split_pane: new_split_pane,
          pivot_tables: new_pivot_tables,
          filter_columns: new_filter_columns,
          sort_state: new_sort_state,
          header_footer_images: new_header_footer_images,
          page_setup: new_page_setup,
          page_margins: new_page_margins,
          header_footer: new_header_footer,
          print_options: new_print_options,
          sheet_protection: new_sheet_protection,
          sheet_view: new_sheet_view,
          sheet_properties: new_sheet_properties,
          sheet_format: new_sheet_format,
          row_breaks: new_row_breaks,
          column_breaks: new_col_breaks,
          protected_ranges: new_protected_ranges,
          cell_watches: new_cell_watches,
          ignored_errors: new_ignored_errors,
          phonetic_properties: new_phonetic_properties,
          selection: new_selection,
          sheet_calc_properties: new_sheet_calc_properties,
          background_image: new_background_image,
          threaded_comments: new_threaded_comments
        )
      end

      # Support pattern matching.
      #: (Array[Symbol]?) -> Hash[Symbol, untyped]
      def deconstruct_keys(_keys)
        {
          name: name,
          rows: rows,
          columns: columns,
          charts: charts,
          conditional_formats: conditional_formats,
          data_validations: data_validations,
          unmapped_data: unmapped_data,
          errors: errors,
          state: state,
          hyperlinks: hyperlinks,
          comments: comments,
          threaded_comments: threaded_comments,
          styles: styles,
          date1904: date1904?,
          dimension: dimension,
          print_area: print_area,
          print_titles: print_titles,
          sparkline_groups: sparkline_groups,
          trim_empty_rows: @trim_empty_rows,
          pad_empty_rows: @pad_empty_rows,
          pad_empty_cells: @pad_empty_cells,
          merged_cells: merged_cells,
          auto_filter: auto_filter,
          tables: tables,
          shapes: shapes,
          freeze_pane: freeze_pane,
          split_pane: split_pane,
          pivot_tables: pivot_tables,
          filter_columns: filter_columns,
          sort_state: sort_state,
          images: images,
          header_footer_images: header_footer_images,
          page_setup: page_setup,
          page_margins: page_margins,
          header_footer: header_footer,
          print_options: print_options,
          sheet_protection: sheet_protection,
          sheet_view: sheet_view,
          sheet_properties: sheet_properties,
          sheet_format: sheet_format,
          row_breaks: row_breaks,
          column_breaks: column_breaks,
          protected_ranges: protected_ranges,
          cell_watches: cell_watches,
          ignored_errors: ignored_errors,
          phonetic_properties: phonetic_properties,
          selection: selection,
          sheet_calc_properties: sheet_calc_properties,
          code_name: code_name,
          background_image: background_image
        }
      end

      # Compare worksheets for equality.
      #: (untyped other) -> bool
      def ==(other)
        return false unless other.is_a?(Worksheet)

        name == other.name && rows == other.rows && columns == other.columns && charts == other.charts &&
          conditional_formats == other.conditional_formats && data_validations == other.data_validations &&
          state == other.state && hyperlinks == other.hyperlinks && comments == other.comments &&
          threaded_comments == other.threaded_comments &&
          merged_cells == other.merged_cells && auto_filter == other.auto_filter &&
          tables == other.tables && shapes == other.shapes && freeze_pane == other.freeze_pane &&
          page_setup == other.page_setup && page_margins == other.page_margins &&
          header_footer == other.header_footer && print_options == other.print_options &&
          sheet_protection == other.sheet_protection && sheet_view == other.sheet_view &&
          sheet_properties == other.sheet_properties && sheet_format == other.sheet_format &&
          row_breaks == other.row_breaks && column_breaks == other.column_breaks &&
          protected_ranges == other.protected_ranges && cell_watches == other.cell_watches &&
          ignored_errors == other.ignored_errors && phonetic_properties == other.phonetic_properties &&
          selection == other.selection && sheet_calc_properties == other.sheet_calc_properties &&
          background_image == other.background_image
      end
      alias eql? ==

      # Computes hash code based on worksheet attributes.
      #
      # @return [Integer]
      #: () -> Integer
      def hash
        [
          self.class, name, rows, columns, charts, conditional_formats, data_validations,
          state, hyperlinks, comments, threaded_comments, merged_cells, auto_filter, tables, shapes, freeze_pane,
          page_setup, page_margins, header_footer, print_options, sheet_protection, sheet_view,
          sheet_properties, sheet_format, row_breaks, column_breaks, protected_ranges,
          cell_watches, ignored_errors, phonetic_properties, selection, sheet_calc_properties, background_image
        ].hash
      end

      FORBIDDEN_NAME_CHARS = %r{[\\/?*\[\]:]|[\x00-\x08\x0B\x0C\x0E-\x1F]}
      private_constant :FORBIDDEN_NAME_CHARS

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
      # @return [Array<String>] List of errors.
      # @api private
      #: (untyped name, untyped rows) -> Array[String]
      def self.validate(name, rows)
        errs = []
        if name.nil? || !name.is_a?(String) || name.empty?
          errs << "worksheet name must be a non-empty String (got #{name.inspect})"
        else
          errs << "worksheet name cannot exceed 31 characters, counted in UTF-16 code units (got #{Ooxml::Utils.utf16_length(name)})" if Ooxml::Utils.utf16_length(name) > 31
          errs << "worksheet name cannot contain \\, /, ?, *, [, ], or :" if name.match?(FORBIDDEN_NAME_CHARS)
          errs << "worksheet name cannot start or end with an apostrophe" if name.start_with?("'") || name.end_with?("'")
          errs << "worksheet name 'History' is reserved by Excel" if name.casecmp?("History")
        end
        errs << "rows must be an Array (got #{rows.class})" unless rows.is_a?(Array)
        if rows.is_a?(Array)
          indices = rows.map(&:index)
          if indices.uniq.size != indices.size
            dups = indices.select { |i| indices.count(i) > 1 }.uniq
            errs << "duplicate row index: #{dups.join(", ")} — row indices within a sheet must be unique"
          end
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
          sheet_calc_properties: @sheet_calc_properties,
          background_image: @background_image, threaded_comments: @threaded_comments,
          pivot_tables: @pivot_tables, split_pane: @split_pane,
          filter_columns: @filter_columns, sort_state: @sort_state,
          header_footer_images: @header_footer_images
        }
      end

      private

      #: () -> String?
      def compute_dimension
        return nil if rows.empty?

        min_r = nil
        max_r = nil
        min_c = nil
        max_c = nil

        rows.each do |r|
          next if r.cells.empty?

          min_r = r.index if min_r.nil? || r.index < min_r
          max_r = r.index if max_r.nil? || r.index > max_r
          r.cells.each do |c|
            min_c = c.column_index if min_c.nil? || c.column_index < min_c
            max_c = c.column_index if max_c.nil? || c.column_index > max_c
          end
        end

        return nil if min_r.nil? || min_c.nil?

        start_cell = "#{Elements::Cell._column_letter(min_c)}#{min_r + 1}"
        end_cell = "#{Elements::Cell._column_letter(max_c)}#{max_r + 1}"
        start_cell == end_cell ? start_cell : "#{start_cell}:#{end_cell}"
      end
    end
  end
end
