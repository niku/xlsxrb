# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Represents a worksheet being streamed sequentially from an XLSX file.
  # Provides O(1) constant-memory streaming over rows and cells.
  #
  # Call {#load} (or {#to_worksheet}) to convert this streaming sheet into an
  # in-memory {Elements::Worksheet} supporting coordinate random access (`sheet["A1"]`).
  #
  # @example Iterate rows and cells in streaming mode (O(1) memory)
  #   Xlsxrb.read("large_data.xlsx") do |sheet|
  #     puts "Processing sheet: #{sheet.name}"
  #     sheet.each_row do |row|
  #       row.each_cell do |cell|
  #         puts "#{cell.ref}: #{cell.value}"
  #       end
  #     end
  #   end
  #
  # @example Load into an in-memory Worksheet for coordinate random access
  #   Xlsxrb.read("data.xlsx") do |sheet|
  #     doc_sheet = sheet.load
  #     puts doc_sheet["A1"].value
  #   end
  #
  # @api public
  class StreamSheet
    [Enumerable].each { |m| include m }

    # Returns the worksheet name.
    #
    # @return [String] The sheet name.
    # @api public
    attr_reader :name #: String

    # Returns the worksheet visibility state (`:visible`, `:hidden`, or `:very_hidden`).
    #
    # @return [Symbol] The sheet visibility state (:visible, :hidden, or :very_hidden).
    # @api public
    attr_reader :state #: Symbol

    # Returns the parsed styles definition associated with this worksheet.
    #
    # @return [Elements::Styles, Hash, nil] The parsed styles definition.
    # @api public
    attr_reader :styles #: (Elements::Styles | Hash[untyped, untyped])?

    # Initializes a streaming worksheet context.
    #
    # @param name [String] The sheet name.
    # @param sheet_source [String, Proc, IO, nil] Raw XML content or chunk supplier/stream.
    # @param shared_strings [Array<String, Elements::RichText>] Shared strings table.
    # @param styles [Elements::Styles, Hash, nil] Optional parsed styles.
    # @param zip_reader [Ooxml::ZipReader, nil] Optional ZipReader context.
    # @param entry_name [String, nil] Archive entry name for this sheet.
    # @param date1904 [Boolean] Whether the 1904 date system is active.
    # @param dimension [String, nil] Sheet dimension reference string (e.g. "A1:Z50000").
    # @param trim_empty_rows [Boolean] Whether to omit trailing empty rows during iteration.
    # @param pad_empty_rows [Boolean] Whether to yield empty rows for skipped row numbers.
    # @param pad_empty_cells [Boolean] Whether to pad missing cells within rows.
    # @param images [Array<Elements::Image>, nil] Optional preloaded images array.
    # @param defined_names [Array<Hash, Elements::DefinedName>, nil] Optional workbook defined names.
    # @param sheet_index [Integer, nil] 0-based worksheet index.
    # @param charts [Array<Elements::Chart>, nil] Optional preloaded charts.
    # @param sparkline_groups [Array<Elements::SparklineGroup>, nil] Optional preloaded sparkline groups.
    # @param print_area [String, nil] Optional print area range.
    # @param print_titles [Elements::PrintTitles, nil] Optional repeating print titles.
    # @param header_footer_images [Array<Elements::HeaderFooterImage>, nil] Optional preloaded header/footer images.
    # @param type_cast [Boolean] Whether to coerce formatted date/time serial numbers into Date/Time instances.
    # @api private
    #: (String name, untyped sheet_source, Array[String | Elements::RichText] shared_strings, ?(Elements::Styles | Hash[untyped, untyped])? styles, ?zip_reader: Ooxml::ZipReader?, ?entry_name: String?, ?state: Symbol, ?date1904: bool, ?dimension: String?, ?trim_empty_rows: bool, ?pad_empty_rows: bool, ?pad_empty_cells: bool, ?images: Array[Elements::Image]?, ?defined_names: Array[untyped]?, ?sheet_index: Integer?, ?charts: Array[Elements::Chart]?, ?sparkline_groups: Array[Elements::SparklineGroup]?, ?print_area: String?, ?print_titles: Elements::PrintTitles?, ?header_footer_images: Array[Elements::HeaderFooterImage]?, ?type_cast: bool, ?max_cells: Integer?, ?cell_counter: Array[Integer]?) -> void
    def initialize(name, sheet_source, shared_strings, styles = nil, zip_reader: nil, entry_name: nil, state: :visible, date1904: false, dimension: nil, trim_empty_rows: false, pad_empty_rows: false, pad_empty_cells: false, images: nil, defined_names: nil, sheet_index: nil, charts: nil, sparkline_groups: nil, print_area: nil, print_titles: nil, header_footer_images: nil, type_cast: false, max_cells: nil, cell_counter: nil)
      @name = name
      @sheet_source = sheet_source
      @shared_strings = shared_strings
      @styles = styles
      @zip_reader = zip_reader
      @entry_name = entry_name
      @state = state ? state.to_sym : :visible
      @date1904 = date1904 ? true : false
      @dimension = dimension
      @dimension_checked = !dimension.nil?
      @sheet_xml = sheet_source if sheet_source.is_a?(String)
      @trim_empty_rows = trim_empty_rows ? true : false
      @pad_empty_rows = pad_empty_rows ? true : false
      @pad_empty_cells = pad_empty_cells ? true : false
      @images = images
      @defined_names = defined_names || []
      @sheet_index = sheet_index
      @charts = charts
      @sparkline_groups = sparkline_groups
      @print_area = print_area
      @print_titles = print_titles
      @header_footer_images = header_footer_images
      @type_cast = type_cast ? true : false
      @max_cells = max_cells
      @cell_counter = cell_counter
      @sheet_calc_properties = nil
      @sheet_calc_properties_loaded = false
    end

    # Returns whether formatted date/time serials are automatically coerced to Date/Time values.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Call {Elements::Cell#typed_value}, or pass +type_cast: true+ to {StreamRow#values} or {#each_row_values}.
    # @api public
    #: () -> bool
    def type_cast?
      Deprecation.warn("StreamSheet#type_cast? is deprecated and will be removed in 0.4.0; call typed_value on a cell, or pass type_cast: true to values or each_row_values.")
      @type_cast ? true : false
    end

    # Returns whether trailing empty rows are omitted during iteration.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Pass +trim_empty_rows:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
    # @api public
    #: () -> bool
    def trim_empty_rows?
      Deprecation.warn("StreamSheet#trim_empty_rows? is deprecated and will be removed in 0.4.0; pass trim_empty_rows: to each, each_row, each_cell, or each_row_values.")
      @trim_empty_rows ? true : false
    end

    # Returns whether skipped rows are padded during iteration.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Pass +pad_empty_rows:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
    # @api public
    #: () -> bool
    def pad_empty_rows?
      Deprecation.warn("StreamSheet#pad_empty_rows? is deprecated and will be removed in 0.4.0; pass pad_empty_rows: to each, each_row, each_cell, or each_row_values.")
      @pad_empty_rows ? true : false
    end

    # Returns whether missing cells within rows are padded during iteration.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Pass +pad_empty_cells:+ to {#each_row}, {#each_cell}, or {#each_row_values}.
    # @api public
    #: () -> bool
    def pad_empty_cells?
      Deprecation.warn("StreamSheet#pad_empty_cells? is deprecated and will be removed in 0.4.0; pass pad_empty_cells: to each, each_row, each_cell, or each_row_values.")
      @pad_empty_cells ? true : false
    end

    # Returns the dimension reference string (e.g. "A1:Z50000"), or nil if not present.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def dimension
      return @dimension if @dimension_checked

      @dimension_checked = true
      @dimension = extract_dimension.freeze
    end

    # Returns the 0-based range of rows defined in the sheet dimension, or nil.
    #
    # @example
    #   sheet.row_range #=> 0..9
    #
    # @return [Range<Integer>, nil]
    # @api public
    #: () -> Range[Integer]?
    def row_range
      bounds = dimension_bounds
      return nil unless bounds

      (bounds.min_row..bounds.max_row)
    end

    # Returns the 0-based range of columns defined in the sheet dimension, or nil.
    #
    # @example
    #   sheet.column_range #=> 0..4
    #
    # @return [Range<Integer>, nil]
    # @api public
    #: () -> Range[Integer]?
    def column_range
      bounds = dimension_bounds
      return nil unless bounds

      (bounds.min_column..bounds.max_column)
    end

    # Returns whether the sheet uses the 1904 date system.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def date1904?
      @date1904
    end

    # Returns whether the sheet is hidden (:hidden or :very_hidden).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def hidden?
      @state == :hidden || @state == :very_hidden
    end

    # Returns whether the sheet is visible.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def visible?
      @state == :visible
    end

    # Returns whether the sheet is very hidden (:very_hidden).
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def very_hidden?
      @state == :very_hidden
    end

    # Iterates over rows in this streaming worksheet with O(1) memory.
    #
    # @overload each_row(&block)
    #   @yield [row]
    #   @yieldparam row [StreamRow, Elements::Row] The current row.
    # @overload each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
    #   @yield [row]
    #   @yieldparam row [StreamRow, Elements::Row] The current row.
    #   @return [void]
    #
    # @overload each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
    #   @return [Enumerator<StreamRow | Elements::Row, void>]
    #
    # @api public
    #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (StreamRow | Elements::Row) -> void } -> void
    #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[StreamRow | Elements::Row, void]
    def each_row(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &)
      return enum_for(:each_row, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block_given?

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

      source = if @sheet_source
                 @sheet_source
               elsif @zip_reader && @entry_name
                 ->(&blk) { @zip_reader.each_entry_chunk(@entry_name, &blk) }
               end

      limit = @max_cells
      if limit
        counter = @cell_counter || [0]
        Ooxml::WorksheetParser.each_row(source, shared_strings: @shared_strings, styles: @styles, date1904: @date1904, trim_empty_rows: trim, pad_empty_rows: pad_rows, pad_empty_cells: pad_cells, type_cast: @type_cast) do |row|
          counter[0] += row.respond_to?(:raw_cell_count) ? row.raw_cell_count : row.cells.size
          raise Xlsxrb::ResourceLimitError, "Resource limit exceeded: cell count exceeds max_cells (#{limit})" if counter[0] > limit

          yield row
        end
      else
        Ooxml::WorksheetParser.each_row(source, shared_strings: @shared_strings, styles: @styles, date1904: @date1904, trim_empty_rows: trim, pad_empty_rows: pad_rows, pad_empty_cells: pad_cells, type_cast: @type_cast, &)
      end
    end

    # Iterates over all cells across all rows continuously with O(1) memory.
    #
    # @overload each_cell(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
    #   @yield [cell]
    #   @yieldparam cell [Elements::Cell] The current cell.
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
      return enum_for(:each_cell, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block_given?

      each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) do |row|
        row.each_cell(&)
      end
    end

    # Iterates over row values directly as Arrays without wrapping cells in Elements::Cell objects.
    #
    # @overload each_row_values(type_cast: false, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
    #   @param type_cast [Boolean] Whether to coerce date/time serial numbers into Date/Time instances.
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
    #   @yield [values]
    #   @yieldparam values [Array<Object>] Row values array.
    #   @return [void]
    #
    # @overload each_row_values(type_cast: false, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
    #   @param type_cast [Boolean] Whether to coerce date/time serial numbers into Date/Time instances.
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows (defaults to sheet setting).
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers (defaults to sheet setting).
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows (defaults to sheet setting).
    #   @return [Enumerator<Array<Object>, void>]
    #
    # @api public
    #: (?type_cast: bool?, ?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (Array[untyped]) -> void } -> void
    #: (?type_cast: bool?, ?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[Array[untyped], void]
    def each_row_values(type_cast: nil, trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
      return enum_for(:each_row_values, type_cast: type_cast, trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) unless block

      cast = type_cast.nil? ? @type_cast : type_cast
      each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells) do |row|
        block.call(row.values(type_cast: cast))
      end
    end

    # Default Enumerable iteration delegates to {#each_row}.
    #
    # @overload each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &block)
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
    #   @yield [row]
    #   @yieldparam row [StreamRow, Elements::Row]
    #   @return [void]
    #
    # @overload each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil)
    #   @param trim_empty_rows [Boolean, nil] Whether to omit trailing empty rows.
    #   @param pad_empty_rows [Boolean, nil] Whether to yield empty rows for skipped row numbers.
    #   @param pad_empty_cells [Boolean, nil] Whether to pad missing cells within rows.
    #   @return [Enumerator<StreamRow | Elements::Row, void>]
    #
    # @api public
    #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) { (StreamRow | Elements::Row) -> void } -> void
    #: (?trim_empty_rows: bool?, ?pad_empty_rows: bool?, ?pad_empty_cells: bool?) -> Enumerator[StreamRow | Elements::Row, void]
    def each(trim_empty_rows: nil, pad_empty_rows: nil, pad_empty_cells: nil, &)
      each_row(trim_empty_rows: trim_empty_rows, pad_empty_rows: pad_empty_rows, pad_empty_cells: pad_empty_cells, &)
    end

    # Loads this sheet completely into an in-memory {Elements::Worksheet},
    # enabling coordinate random access (`sheet["A1"]`) and row lookups (`row_at`).
    #
    # @return [Elements::Worksheet] The fully parsed in-memory worksheet.
    # @api public
    #: () -> Elements::Worksheet
    def load
      Xlsxrb.send(
        :build_worksheet,
        @name,
        raw_sheet_xml,
        @shared_strings,
        @styles,
        state: @state,
        zip_reader: @zip_reader,
        entry_name: @entry_name,
        hyperlinks: hyperlinks,
        comments: comments,
        threaded_comments: threaded_comments,
        images: images,
        charts: charts,
        sparkline_groups: sparkline_groups,
        print_area: print_area,
        print_titles: print_titles,
        date1904: @date1904,
        type_cast: @type_cast,
        dimension: dimension,
        trim_empty_rows: @trim_empty_rows,
        pad_empty_rows: @pad_empty_rows,
        pad_empty_cells: @pad_empty_cells,
        columns: columns,
        merged_cells: merged_cells,
        auto_filter: auto_filter,
        filter_columns: filter_columns,
        sort_state: sort_state,
        tables: tables,
        pivot_tables: pivot_tables,
        shapes: shapes,
        freeze_pane: freeze_pane,
        split_pane: split_pane,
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
        selections: selections,
        sheet_calc_properties: sheet_calculation_properties,
        background_image: background_image,
        header_footer_images: header_footer_images,
        max_cells: @max_cells,
        cell_counter: @cell_counter
      )
    end

    # Returns hyperlinks configured for this worksheet as a Hash of cell references to {Elements::Hyperlink} objects.
    # In 0.4.0 this is an Array of the hyperlinks, each with its {Elements::Hyperlink#ref}; {#hyperlinks_by_ref} is the Hash.
    #
    # @return [Hash<String, Elements::Hyperlink>]
    # @api public
    #: () -> Hash[String, Elements::Hyperlink]
    def hyperlinks
      @hyperlinks ||= Xlsxrb.send(:resolve_hyperlinks, raw_sheet_xml, zip_reader: @zip_reader, entry_name: @entry_name).freeze
    end

    # Returns the hyperlinks of the sheet by the reference of their cell or range (e.g. "A1").
    #
    # @return [Hash<String, Elements::Hyperlink>]
    # @api public
    #: () -> Hash[String, Elements::Hyperlink]
    def hyperlinks_by_ref
      hyperlinks
    end

    # Returns hyperlink metadata for a specific cell reference, or nil.
    #
    # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
    # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
    # @return [Elements::Hyperlink, nil]
    # @api public
    #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Hyperlink?
    def hyperlink(ref_or_row, col = nil)
      ref = if col
              c_idx = Elements::Cell._column_index(col)
              "#{Elements::Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
            else
              ref_or_row.to_s.upcase
            end
      hyperlinks[ref]
    end

    # Returns comments configured for this worksheet as an Array of {Elements::Comment} objects.
    #
    # @return [Array<Elements::Comment>]
    # @api public
    #: () -> Array[Elements::Comment]
    def comments
      @comments ||= begin
        raw = Xlsxrb.send(:resolve_comments, zip_reader: @zip_reader, entry_name: @entry_name)
        raw.map do |c|
          if c.is_a?(Elements::Comment)
            c
          else
            Elements::Comment.new(
              ref: c[:ref] || c[:cell],
              author: c[:author],
              text: c[:text],
              visible: c[:visible] || false,
              from_column: c[:from_column],
              from_column_offset: c[:from_column_offset],
              from_row: c[:from_row],
              from_row_offset: c[:from_row_offset],
              to_column: c[:to_column],
              to_column_offset: c[:to_column_offset],
              to_row: c[:to_row],
              to_row_offset: c[:to_row_offset]
            )
          end
        end.freeze
      end
    end

    # Returns comment metadata for a specific cell reference, or nil.
    #
    # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
    # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
    # @return [Elements::Comment, nil]
    # @api public
    #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::Comment?
    def comment(ref_or_row, col = nil)
      ref = if col
              c_idx = Elements::Cell._column_index(col)
              "#{Elements::Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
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
      @comments_by_ref ||= comments.each_with_object({}) do |c, acc|
        r = c.respond_to?(:ref) ? c.ref : (c[:ref] || c[:cell])
        acc[r.to_s.upcase] = c if r
      end.freeze
    end

    # Returns threaded comments configured for this worksheet as an Array of {Elements::ThreadedComment} objects.
    #
    # @return [Array<Elements::ThreadedComment>]
    # @api public
    #: () -> Array[Elements::ThreadedComment]
    def threaded_comments
      @threaded_comments ||= begin
        raw = Xlsxrb.send(:resolve_threaded_comments, zip_reader: @zip_reader, entry_name: @entry_name)
        raw.map do |tc|
          if tc.is_a?(Elements::ThreadedComment)
            tc
          else
            Elements::ThreadedComment.new(
              id: tc[:id],
              ref: tc[:ref] || tc[:cell],
              author: tc[:author],
              text: tc[:text],
              parent_id: tc[:parent_id],
              resolved: tc[:resolved] || tc[:done] || false,
              created_at: tc[:created_at] || tc[:dt],
              author_id: tc[:author_id] || tc[:person_id],
              provider_id: tc[:provider_id]
            )
          end
        end.freeze
      end
    end

    # Returns the root threaded comment for a specific cell reference, or nil.
    #
    # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
    # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
    # @return [Elements::ThreadedComment, nil]
    # @api public
    #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Elements::ThreadedComment?
    def threaded_comment(ref_or_row, col = nil)
      ref = if col
              c_idx = Elements::Cell._column_index(col)
              "#{Elements::Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
            else
              ref_or_row.to_s.upcase
            end
      threaded_comments_by_ref[ref]&.first
    end

    # Returns threaded comments for a specific cell reference, or empty array.
    #
    # @param ref_or_row [String, Symbol, Integer] Cell reference (e.g. "A1") or 0-based row index.
    # @param col [Integer, String, Symbol, nil] Optional 0-based column index or column letter/Symbol.
    # @return [Array<Elements::ThreadedComment>]
    # @api public
    #: (String | Symbol | Integer ref_or_row, ?Integer | String | Symbol | nil col) -> Array[Elements::ThreadedComment]
    def threaded_comments_at(ref_or_row, col = nil)
      ref = if col
              c_idx = Elements::Cell._column_index(col)
              "#{Elements::Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
            else
              ref_or_row.to_s.upcase
            end
      threaded_comments_by_ref[ref] || Elements::EMPTY_ARRAY
    end

    # Returns threaded comments indexed by cell reference.
    #
    # @return [Hash<String, Array<Elements::ThreadedComment>>]
    # @api public
    #: () -> Hash[String, Array[Elements::ThreadedComment]]
    def threaded_comments_by_ref
      @threaded_comments_by_ref ||= threaded_comments.each_with_object({}) do |c, acc|
        r = c.ref
        (acc[r.to_s.upcase] ||= []) << c if r
      end.each_value(&:freeze).freeze
    end

    # Returns all embedded images in this worksheet.
    #
    # @return [Array<Elements::Image>]
    # @api public
    #: () -> Array[Elements::Image]
    def images
      @images ||= Xlsxrb.send(:resolve_images, zip_reader: @zip_reader, entry_name: @entry_name).freeze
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
              c_idx = Elements::Cell._column_index(col)
              "#{Elements::Cell._column_letter(c_idx)}#{ref_or_row.to_i + 1}"
            else
              ref_or_row.to_s.upcase
            end
      images.select { |img| img.ref == ref }.freeze
    end

    # Returns merged cell ranges (e.g. ["A1:B2"]) for this worksheet.
    #
    # @return [Array<String>]
    # @api public
    #: () -> Array[String]
    def merged_cells
      @merged_cells ||= if Ooxml::Utils.element?(raw_sheet_xml, "mergeCell")
                          listener = Ooxml::Reader::MergeCellsListener.new
                          Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                          listener.ranges.each(&:freeze).freeze
                        else
                          Elements::EMPTY_ARRAY
                        end
    end

    # Returns the auto-filter range (e.g. "A1:E100") for this worksheet, or nil if none.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def auto_filter
      @auto_filter ||= auto_filter_data[:ref].freeze
    end

    # Returns column filter rules defined for this worksheet.
    #
    # @return [Hash<Integer, Elements::FilterColumn>]
    # @api public
    #: () -> Hash[Integer, Elements::FilterColumn]
    def filter_columns
      @filter_columns ||= (auto_filter_data[:filter_columns] || {}).to_h do |col_id, filter|
        fc = if filter.is_a?(Elements::FilterColumn)
               filter
             else
               Elements::FilterColumn.from_spec(col_id, filter)
             end
        [col_id, fc]
      end.freeze
    end

    # Returns data validation rules configured for this worksheet.
    #
    # @return [Array<Elements::DataValidation>]
    # @api public
    #: () -> Array[Elements::DataValidation]
    def data_validations
      @data_validations ||= if Ooxml::Utils.element?(raw_sheet_xml, "dataValidation")
                              listener = Ooxml::Reader::DataValidationsListener.new
                              Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                              listener.validations.map do |dv|
                                dv.is_a?(Elements::DataValidation) ? dv : Elements::DataValidation.new(**dv)
                              end.freeze
                            else
                              [].freeze
                            end
    end

    # Returns conditional formatting rules configured for this worksheet.
    #
    # Corresponds to ECMA-376 Part 4 §18.3.1.18 (<conditionalFormatting> and <cfRule> elements).
    #
    # @return [Array<Elements::ConditionalFormat>]
    # @api public
    #: () -> Array[Elements::ConditionalFormat]
    def conditional_formats
      @conditional_formats ||= if Ooxml::Utils.element?(raw_sheet_xml, "conditionalFormatting")
                                 listener = Ooxml::Reader::ConditionalFormattingListener.new
                                 Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                                 listener.rules.map do |cf|
                                   cf.is_a?(Elements::ConditionalFormat) ? cf : Elements::ConditionalFormat.new(**cf)
                                 end.freeze
                               else
                                 [].freeze
                               end
    end

    # Returns tables defined in this worksheet.
    #
    # @return [Array<Elements::Table>]
    # @api public
    #: () -> Array[Elements::Table]
    def tables
      @tables ||= begin
        raw = Xlsxrb.send(:resolve_tables, zip_reader: @zip_reader, entry_name: @entry_name)
        raw.map do |tb|
          if tb.is_a?(Elements::Table)
            tb
          else
            cols = (tb[:columns] || []).map { |col| col.is_a?(Elements::TableColumn) ? col : Elements::TableColumn.new(**col) }
            si = tb[:style_info] || Elements::Table.style_info_from(tb)
            si = Elements::TableStyleInfo.new(**si) if si.is_a?(Hash)
            Elements::Table.new(**tb, columns: cols, style_info: si)
          end
        end.freeze
      end
    end

    # Returns pivot tables defined in this worksheet.
    #
    # @return [Array<Elements::PivotTable>]
    # @api public
    #: () -> Array[Elements::PivotTable]
    def pivot_tables
      @pivot_tables ||= begin
        raw = Xlsxrb.send(:resolve_pivot_tables, zip_reader: @zip_reader, entry_name: @entry_name)
        raw.map do |pt|
          pt.is_a?(Elements::PivotTable) ? pt : Elements::PivotTable.new(**pt)
        end.freeze
      end
    end

    # Returns shapes defined in this worksheet.
    #
    # @return [Array<Elements::Shape>]
    # @api public
    #: () -> Array[Elements::Shape]
    def shapes
      @shapes ||= begin
        raw = Xlsxrb.send(:resolve_shapes, zip_reader: @zip_reader, entry_name: @entry_name)
        raw.map do |s|
          s.is_a?(Elements::Shape) ? s : Elements::Shape.new(**s)
        end.freeze
      end
    end

    # Returns freeze pane settings for this worksheet, or nil if none.
    #
    # @return [Elements::FreezePane, nil]
    # @api public
    #: () -> Elements::FreezePane?
    def freeze_pane
      pane = sheet_view_data[:pane]
      return unless pane && pane[:state] == :frozen

      pane.is_a?(Elements::FreezePane) ? pane : Elements::FreezePane.new(**pane)
    end

    # Returns split pane settings for this worksheet, or nil if none.
    #
    # @return [Elements::SplitPane, nil]
    # @api public
    #: () -> Elements::SplitPane?
    def split_pane
      pane = sheet_view_data[:pane]
      return unless pane && pane[:state] != :frozen

      pane.is_a?(Elements::SplitPane) ? pane : Elements::SplitPane.new(**pane)
    end

    # Returns sheet view properties for this worksheet.
    #
    # @return [Elements::SheetView]
    # @api public
    #: () -> Elements::SheetView
    def sheet_view
      v = sheet_view_data[:view] || {}
      v.is_a?(Elements::SheetView) ? v : Elements::SheetView.new(**v)
    end

    # Returns sort state configuration for this worksheet, or nil if none.
    #
    # @return [Elements::SortState, nil]
    # @api public
    #: () -> Elements::SortState?
    def sort_state
      @sort_state ||= if Ooxml::Utils.element?(raw_sheet_xml, "sortState")
                        listener = Ooxml::Reader::SortStateListener.new
                        Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                        st = listener.sort_state
                        if st
                          st.is_a?(Elements::SortState) ? st : Elements::SortState.new(**st)
                        end
                      end
    end

    # Returns the selection of each pane of this worksheet, in the order of the file. A sheet that
    # is neither frozen nor split has one pane.
    #
    # @return [Array<Elements::Selection>]
    # @api public
    #: () -> Array[Elements::Selection]
    def selections
      sheet_view_data[:selections].map { |sel| Elements::Selection.new(**sel) }.freeze
    end

    # Returns the last selection of this worksheet, or nil if none.
    #
    # @return [Elements::Selection, nil]
    # @deprecated Removed in 0.4.0. Use {#selections}, which has the selection of each pane.
    # @api public
    #: () -> Elements::Selection?
    def selection
      Deprecation.warn("StreamSheet#selection is deprecated and will be removed in 0.4.0; use selections.")
      selections.last
    end

    # Returns sheet protection settings as a hash, or nil if unprotected.
    #
    # @return [Elements::SheetProtection, nil]
    # @api public
    #: () -> Elements::SheetProtection?
    def sheet_protection
      @sheet_protection ||= if Ooxml::Utils.element?(raw_sheet_xml, "sheetProtection")
                              listener = Ooxml::Reader::SheetProtectionListener.new
                              Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                              sp = listener.protection
                              if sp
                                sp.is_a?(Elements::SheetProtection) ? sp : Elements::SheetProtection.new(**sp)
                              end
                            end
    end

    # Returns sheet-level properties (tabColor, outlinePr, sheetPr) for this worksheet.
    #
    # @return [Elements::SheetProperties]
    # @api public
    #: () -> Elements::SheetProperties
    def sheet_properties
      @sheet_properties ||= begin
        raw = if Ooxml::Utils.element?(raw_sheet_xml, "sheetPr")
                listener = Ooxml::Reader::SheetPropertiesListener.new
                Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                listener.properties
              else
                {}
              end
        raw.is_a?(Elements::SheetProperties) ? raw : Elements::SheetProperties.new(**Elements::Color.fold_tab_color(raw))
      end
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
      sheet_calculation_properties&.full_calculation_on_load? || false
    end

    # Returns whether full calculation on load is enabled on this worksheet.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Use {#full_calculation_on_load?}.
    # @api public
    #: () -> bool
    def full_calc_on_load?
      Deprecation.warn("StreamSheet#full_calc_on_load? is deprecated and will be removed in 0.4.0; use full_calculation_on_load?.")
      full_calculation_on_load?
    end

    # Returns sheet calculation properties (<sheetCalcPr>), or nil if not present.
    #
    # @return [Elements::SheetCalculationProperties, nil]
    # @deprecated Removed in 0.4.0. Use {#sheet_calculation_properties}.
    # @api public
    #: () -> Elements::SheetCalculationProperties?
    def sheet_calc_properties
      Deprecation.warn("StreamSheet#sheet_calc_properties is deprecated and will be removed in 0.4.0; use sheet_calculation_properties.")
      sheet_calculation_properties
    end

    # Returns sheet calculation properties (<sheetCalcPr>), or nil if not present.
    #
    # @return [Elements::SheetCalculationProperties, nil]
    # @api public
    #: () -> Elements::SheetCalculationProperties?
    def sheet_calculation_properties
      return @sheet_calc_properties if @sheet_calc_properties_loaded

      @sheet_calc_properties_loaded = true
      return @sheet_calc_properties = nil unless Ooxml::Utils.element?(raw_sheet_xml, "sheetCalcPr")

      listener = Ooxml::Reader::SheetPropertiesListener.new
      Ooxml::XmlParser.parse(raw_sheet_xml, listener)
      raw = listener.sheet_calc_properties
      @sheet_calc_properties = raw ? Elements::SheetCalculationProperties.new(**raw) : nil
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

    # Returns the outline settings of the worksheet: where the summary rows and columns of grouped
    # rows and columns sit, and whether outline symbols and outline styles are used.
    #
    # The object equals the one that {Elements::Worksheet#outline_properties} returns for the same
    # sheet. A sheet without outline settings gives one whose attributes are all nil.
    #
    # @return [Elements::OutlineProperties]
    # @api public
    #: () -> Elements::OutlineProperties
    def outline_properties
      Elements::OutlineProperties.new(**sheet_properties.to_h.slice(*DslHelpers::OUTLINE_PROPERTY_KEYS))
    end

    # Returns sheet format properties (defaultRowHeight, defaultColWidth, baseColWidth) for this worksheet.
    #
    # @return [Elements::SheetFormat]
    # @api public
    #: () -> Elements::SheetFormat
    def sheet_format
      @sheet_format ||= begin
        raw = if Ooxml::Utils.element?(raw_sheet_xml, "sheetFormatPr")
                listener = Ooxml::Reader::SheetFormatListener.new
                Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                listener.properties
              else
                {}
              end
        raw.is_a?(Elements::SheetFormat) ? raw : Elements::SheetFormat.new(**raw)
      end
    end

    # Returns page setup configurations for this worksheet.
    #
    # @return [Elements::PageSetup]
    # @api public
    #: () -> Elements::PageSetup
    def page_setup
      @page_setup ||= begin
        ps = print_page_data[:page_setup] || {}
        ps.is_a?(Elements::PageSetup) ? ps : Elements::PageSetup.new(**ps)
      end
    end

    # Returns page margins for this worksheet, or nil if none.
    #
    # @return [Elements::PageMargins, nil]
    # @api public
    #: () -> Elements::PageMargins?
    def page_margins
      @page_margins ||= begin
        pm = print_page_data[:page_margins]
        if pm
          pm.is_a?(Elements::PageMargins) ? pm : Elements::PageMargins.new(**pm)
        end
      end
    end

    # Returns header/footer configurations for this worksheet.
    #
    # @return [Elements::HeaderFooter]
    # @api public
    #: () -> Elements::HeaderFooter
    def header_footer
      @header_footer ||= begin
        hf = print_page_data[:header_footer] || {}
        hf.is_a?(Elements::HeaderFooter) ? hf : Elements::HeaderFooter.new(**hf)
      end
    end

    # Returns print options for this worksheet.
    #
    # @return [Elements::PrintOptions]
    # @api public
    #: () -> Elements::PrintOptions
    def print_options
      @print_options ||= begin
        po = print_page_data[:print_options] || {}
        po.is_a?(Elements::PrintOptions) ? po : Elements::PrintOptions.new(**po)
      end
    end

    # Returns explicit row page breaks for this worksheet.
    #
    # @return [Array<Elements::PageBreak>]
    # @api public
    #: () -> Array[Elements::PageBreak]
    def row_breaks
      @row_breaks ||= (print_page_data[:row_breaks] || []).map do |rb|
        rb.is_a?(Elements::PageBreak) ? rb : Elements::PageBreak.new(**rb)
      end.freeze
    end

    # Returns explicit column page breaks for this worksheet.
    #
    # @return [Array<Elements::PageBreak>]
    # @api public
    #: () -> Array[Elements::PageBreak]
    def column_breaks
      @column_breaks ||= (print_page_data[:column_breaks] || []).map do |cb|
        cb.is_a?(Elements::PageBreak) ? cb : Elements::PageBreak.new(**cb)
      end.freeze
    end

    # Returns protected ranges defined for this worksheet.
    #
    # @return [Array<Elements::ProtectedRange>]
    # @api public
    #: () -> Array[Elements::ProtectedRange]
    def protected_ranges
      @protected_ranges ||= if Ooxml::Utils.element?(raw_sheet_xml, "protectedRanges")
                              listener = Ooxml::Reader::ProtectedRangesListener.new
                              Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                              listener.ranges.map do |pr|
                                pr.is_a?(Elements::ProtectedRange) ? pr : Elements::ProtectedRange.new(**pr)
                              end.freeze
                            else
                              [].freeze
                            end
    end

    # Returns cell watch cell references defined for this worksheet.
    #
    # @return [Array<String>]
    # @api public
    #: () -> Array[String]
    def cell_watches
      @cell_watches ||= if Ooxml::Utils.element?(raw_sheet_xml, "cellWatches")
                          listener = Ooxml::Reader::CellWatchesListener.new
                          Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                          listener.watches.each(&:freeze).freeze
                        else
                          Elements::EMPTY_ARRAY
                        end
    end

    # Returns ignored error rules defined for this worksheet.
    #
    # @return [Array<Elements::IgnoredError>]
    # @api public
    #: () -> Array[Elements::IgnoredError]
    def ignored_errors
      @ignored_errors ||= if Ooxml::Utils.element?(raw_sheet_xml, "ignoredErrors")
                            listener = Ooxml::Reader::IgnoredErrorsListener.new
                            Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                            listener.errors.map do |ie|
                              ie.is_a?(Elements::IgnoredError) ? ie : Elements::IgnoredError.new(**ie)
                            end.freeze
                          else
                            [].freeze
                          end
    end

    # Returns phonetic properties defined for this worksheet, or nil.
    #
    # @return [Elements::PhoneticProperties, nil]
    # @api public
    #: () -> Elements::PhoneticProperties?
    def phonetic_properties
      @phonetic_properties ||= if Ooxml::Utils.element?(raw_sheet_xml, "phoneticPr")
                                 listener = Ooxml::Reader::PhoneticPrListener.new
                                 Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                                 pp = listener.phonetic_pr
                                 if pp
                                   pp.is_a?(Elements::PhoneticProperties) ? pp : Elements::PhoneticProperties.new(**pp)
                                 end
                               end
    end

    # Returns the background image configured for this worksheet, or nil.
    #
    # @return [Elements::BackgroundImage, nil]
    # @api public
    #: () -> Elements::BackgroundImage?
    def background_image
      @background_image ||= begin
        bi = Xlsxrb.send(:resolve_background_image, raw_sheet_xml, zip_reader: @zip_reader, entry_name: @entry_name)
        if bi
          bi.is_a?(Elements::BackgroundImage) ? bi : Elements::BackgroundImage.new(**bi)
        end
      end
    end

    # Closes any underlying reader resources.
    # @api private
    #: () -> void
    def close
      @zip_reader&.close
      nil
    end

    # Returns the 0-based bounds of the dimension ref, or nil when there is no ref or it is not a cell range.
    #
    # @example
    #   sheet.dimension_bounds.to_h #=> { min_row: 0, max_row: 4, min_column: 0, max_column: 2 }
    #
    # @return [Elements::DimensionBounds, nil]
    # @api public
    #: () -> Elements::DimensionBounds?
    def dimension_bounds
      return @dimension_bounds if defined?(@dimension_bounds)

      ref = dimension
      return @dimension_bounds = nil unless ref

      first_ref, last_ref = ref.split(":", 2)
      first_coords = Elements::Cell._parse_ref(first_ref)
      return @dimension_bounds = nil unless first_coords

      last_coords = last_ref ? Elements::Cell._parse_ref(last_ref) : first_coords
      return @dimension_bounds = nil unless last_coords

      min_row, min_column = first_coords
      max_row, max_column = last_coords
      @dimension_bounds = Elements::DimensionBounds.new(min_row: min_row, max_row: max_row, min_column: min_column, max_column: max_column)
    end

    # Returns column definitions for this worksheet.
    #
    # @return [Array<Elements::Column>]
    # @api public
    #: () -> Array[Elements::Column]
    def columns
      @columns ||= begin
        raw_columns = Ooxml::WorksheetParser.parse_columns(raw_sheet_xml)
        raw_columns.map do |rc|
          start_idx = (rc[:min] || 1) - 1
          end_idx = rc[:max] ? rc[:max] - 1 : nil
          Elements::Column.new(
            index: start_idx,
            width: rc[:width],
            hidden: rc[:hidden] || false,
            custom_width: rc[:custom_width] || false,
            best_fit: rc[:best_fit] || false,
            collapsed: rc[:collapsed] || false,
            outline_level: rc[:outline_level],
            style_index: rc[:style_index],
            end_index: (end_idx && end_idx != start_idx ? end_idx : nil),
            unmapped_data: Elements::EMPTY_HASH
          )
        end.freeze
      end
    end

    # Returns charts defined in this worksheet.
    #
    # @return [Array<Elements::Chart>]
    # @api public
    #: () -> Array[Elements::Chart]
    def charts
      @charts ||= Xlsxrb.send(:resolve_charts, zip_reader: @zip_reader, entry_name: @entry_name).freeze
    end

    # Returns sparkline groups defined in this worksheet.
    #
    # @return [Array<Elements::SparklineGroup>]
    # @api public
    #: () -> Array[Elements::SparklineGroup]
    def sparkline_groups
      @sparkline_groups ||= begin
        groups = if raw_sheet_xml&.include?("sparklineGroup")
                   Xlsxrb.send(:resolve_sparkline_groups, raw_sheet_xml)
                 else
                   []
                 end
        groups.map { |sg| sg.is_a?(Elements::SparklineGroup) ? sg : Elements::SparklineGroup.new(**sg) }.freeze
      end
    end

    # Returns the print area range for this worksheet, or nil if unset.
    #
    # @return [String, nil]
    # @api public
    #: () -> String?
    def print_area
      return @print_area if defined?(@print_area_resolved) && @print_area_resolved

      @print_area_resolved = true
      @print_area ||= Xlsxrb.send(:extract_sheet_print_area, @defined_names, @name, @sheet_index).freeze
    end

    # Returns print titles configuration for this worksheet, or nil if unset.
    #
    # @return [Elements::PrintTitles, nil]
    # @api public
    #: () -> Elements::PrintTitles?
    def print_titles
      return @print_titles if defined?(@print_titles_resolved) && @print_titles_resolved

      @print_titles_resolved = true
      @print_titles ||= Xlsxrb.send(:extract_sheet_print_titles, @defined_names, @name, @sheet_index)
    end

    # Returns whether the worksheet has any structural or schema validation errors.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def valid?
      errors.empty?
    end

    # Returns the validation errors of this worksheet.
    #
    # @return [Array<Elements::ValidationError>]
    # @api public
    #: () -> Array[Elements::ValidationError]
    def errors
      Elements::EMPTY_ERRORS
    end

    # Returns unmapped metadata for this worksheet.
    #
    # @return [Hash[Symbol, untyped]]
    # @api public
    #: () -> Hash[Symbol, untyped]
    def unmapped_data
      Elements::EMPTY_HASH
    end

    # Returns header/footer images configured for this worksheet.
    #
    # @return [Array<Elements::HeaderFooterImage>]
    # @api public
    #: () -> Array[Elements::HeaderFooterImage]
    def header_footer_images
      @header_footer_images ||= begin
        imgs = if raw_sheet_xml&.include?("legacyDrawingHF")
                 Xlsxrb.send(:resolve_header_footer_images, raw_sheet_xml, zip_reader: @zip_reader, entry_name: @entry_name)
               else
                 []
               end
        imgs.map { |img| img.is_a?(Elements::HeaderFooterImage) ? img : Elements::HeaderFooterImage.new(**img) }.freeze
      end
    end

    # Converts this worksheet into a Hash matching {Elements::Worksheet#to_h}.
    # Loads the worksheet into memory to materialize all attributes.
    #
    # @return [Hash{Symbol => Object}]
    # @api public
    #: () -> Hash[Symbol, untyped]
    def to_h
      load.to_h
    end

    private

    #: () -> Hash[Symbol, untyped]
    def auto_filter_data
      @auto_filter_data ||= if Ooxml::Utils.element?(raw_sheet_xml, "autoFilter")
                              listener = Ooxml::Reader::AutoFilterListener.new
                              Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                              { ref: listener.ref, filter_columns: listener.filter_columns }
                            else
                              { ref: nil, filter_columns: {} }
                            end
    end

    #: () -> Hash[Symbol, untyped]
    def sheet_view_data
      @sheet_view_data ||= if Ooxml::Utils.element?(raw_sheet_xml, "sheetView")
                             listener = Ooxml::Reader::SheetViewListener.new
                             Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                             { view: listener.view, pane: listener.pane, selections: listener.selections }
                           else
                             { view: {}, pane: nil, selections: [] }
                           end
    end

    #: () -> Hash[Symbol, untyped]
    def print_page_data
      @print_page_data ||= if raw_sheet_xml.match?(/[<:](?:pageSetup|pageMargins|headerFooter|printOptions|rowBreaks|colBreaks)\b/)
                             listener = Ooxml::Reader::PrintPageListener.new
                             Ooxml::XmlParser.parse(raw_sheet_xml, listener)
                             {
                               page_margins: listener.page_margins,
                               page_setup: listener.page_setup,
                               header_footer: listener.header_footer,
                               print_options: listener.print_options,
                               row_breaks: listener.row_breaks,
                               column_breaks: listener.column_breaks
                             }
                           else
                             {
                               page_margins: nil,
                               page_setup: {},
                               header_footer: {},
                               print_options: {},
                               row_breaks: [],
                               column_breaks: []
                             }
                           end
    end

    #: () -> String
    def raw_sheet_xml
      @raw_sheet_xml ||= if @sheet_source.is_a?(String)
                           @sheet_source
                         elsif @zip_reader && @entry_name
                           @zip_reader.read_entry(@entry_name) || ""
                         elsif @sheet_source.respond_to?(:call)
                           buf = +""
                           @sheet_source.call { |c| buf << c }
                           buf.force_encoding(Encoding::UTF_8)
                         else
                           ""
                         end
    end

    DIMENSION_SCAN_LIMIT = 1024 * 1024
    private_constant :DIMENSION_SCAN_LIMIT

    DIMENSION_RE = /<(?:[a-zA-Z0-9_]+:)?dimension\b[^>]*\bref=["']([^"']+)["']/
    private_constant :DIMENSION_RE

    # Returns the ref of the <dimension> element in +xml+, or nil. Text that is not valid
    # UTF-8 is searched as bytes.
    #: (String xml) -> String?
    def dimension_ref_in(xml)
      return nil unless xml.include?("dimension")
      return xml.slice(DIMENSION_RE, 1) if xml.valid_encoding?

      xml.b.slice(DIMENSION_RE, 1)&.force_encoding(Encoding::UTF_8)&.scrub
    end

    # Extracts dimension reference from XML source lazily without parsing the entire file.
    #: () -> String?
    def extract_dimension
      if @sheet_source.is_a?(String)
        dimension_ref_in(@sheet_source)
      elsif @zip_reader && @entry_name
        buf = +""
        dim = nil
        @zip_reader.each_entry_chunk(@entry_name) do |chunk|
          buf << chunk
          dim = dimension_ref_in(buf)
          break if dim
          break if buf.include?("<sheetData") || buf.include?(":sheetData")
          # <dimension> precedes <sheetData>; a part with neither is not searched to its end.
          break if buf.bytesize > DIMENSION_SCAN_LIMIT
        end
        dim
      elsif @sheet_source.respond_to?(:call)
        buf = +""
        dim = nil
        @sheet_source.call do |chunk|
          buf << chunk
          dim = dimension_ref_in(buf)
          break if dim
          break if buf.include?("<sheetData") || buf.include?(":sheetData")
          # <dimension> precedes <sheetData>; a part with neither is not searched to its end.
          break if buf.bytesize > DIMENSION_SCAN_LIMIT
        end
        dim
      elsif @sheet_source.respond_to?(:seek) && @sheet_source.respond_to?(:pos)
        pos = @sheet_source.pos
        buf = @sheet_source.read(65_536) || ""
        @sheet_source.seek(pos, IO::SEEK_SET)
        dimension_ref_in(buf)
      else
        dimension_ref_in(raw_sheet_xml)
      end
    end
  end
end
