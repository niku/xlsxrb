# frozen_string_literal: true

# rbs_inline: enabled

require_relative "elements/cell"
require_relative "ooxml/utils"

module Xlsxrb
  # Internal helper module for normalizing and validating DSL arguments
  # shared between {WorksheetBuilder} (in-memory) and {StreamWriter} (streaming).
  #
  # @api private
  module DslHelpers
    # Normalizes merge cell range string into a canonical range reference (e.g. "A1:C3").
    #
    # @param range [String]
    # @param strict_excel_mode [Boolean]
    # @return [String]
    #: (String range, ?strict_excel_mode: bool) -> String
    def self.normalize_merge_range(range, strict_excel_mode: true)
      str = range.to_s
      raise ArgumentError, "Invalid merge range format: '#{str}'. Expected format like 'A1:B2'." if strict_excel_mode && !str.match?(/\A[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?\z/)

      str
    end

    # Normalizes sheet protection options and hashes plain-text password if supplied.
    #
    # @param opts [Hash]
    # @param element_class [Class, nil] Optional metadata record class for strict keyword validation.
    # @return [Hash]
    #: (Hash[untyped, untyped] opts, ?element_class: Class?) -> Hash[Symbol, untyped]
    def self.normalize_protection_options(opts, element_class: nil)
      normalized = opts.transform_keys(&:to_sym)
      plain_password = normalized[:password]
      needs_hash = plain_password.is_a?(String) && !plain_password.empty? &&
                   normalized[:algorithm_name].nil? && normalized[:hash_value].nil? &&
                   normalized[:salt_value].nil? && normalized[:spin_count].nil? &&
                   !plain_password.match?(/\A[0-9A-Fa-f]{4}\z/)
      if needs_hash
        normalized.delete(:password)
        normalized.merge!(Ooxml::Utils.hash_password(plain_password))
      end
      element_class ? Elements::StrictKeywords.normalize(element_class, normalized) : normalized
    end

    # Normalizes workbook protection options. A plain-text +password+ is hashed into
    # algorithm_name, hash_value, salt_value, and spin_count (as for sheet protection); a
    # legacy 4-digit hexadecimal hash is kept as workbook_password.
    #
    # @param opts [Hash]
    # @return [Hash]
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_workbook_protection(opts)
      normalized = opts.transform_keys(&:to_sym)
      password = normalized.delete(:password)
      if !password.nil? && !password.to_s.empty?
        if password.to_s.match?(/\A[0-9A-Fa-f]{4}\z/)
          normalized[:workbook_password] ||= password.to_s
        else
          normalized.merge!(Ooxml::Utils.hash_password(password.to_s))
        end
      end
      Elements::StrictKeywords.normalize(Elements::WorkbookProtection, normalized)
    end

    # Normalizes column index or letter or Range to an array of 0-based column integers.
    #
    # @param index [Integer, String, Symbol, Range, Array]
    # @return [Array<Integer>]
    #: (untyped index) -> Array[Integer]
    def self.normalize_column_indices(index)
      case index
      when Range, Array
        index.map { |i| Elements::Cell._column_index(i) }
      else
        [Elements::Cell._column_index(index)]
      end
    end

    # Normalizes page margins into a compact hash.
    #
    # @param left [Float, nil]
    # @param right [Float, nil]
    # @param top [Float, nil]
    # @param bottom [Float, nil]
    # @param header [Float, nil]
    # @param footer [Float, nil]
    # @return [Hash{Symbol => Float}]
    #: (?left: Float?, ?right: Float?, ?top: Float?, ?bottom: Float?, ?header: Float?, ?footer: Float?) -> Hash[Symbol, Float]
    def self.normalize_page_margins(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
      { left: left, right: right, top: top, bottom: bottom, header: header, footer: footer }.compact
    end

    TOTALS_ROW_FUNCTIONS = {
      sum: "sum",
      average: "average",
      count: "count",
      count_nums: "countNums",
      countnums: "countNums",
      max: "max",
      min: "min",
      std_dev: "stdDev",
      stddev: "stdDev",
      var: "var",
      custom: "custom"
    }.freeze

    # Normalizes table options hash.
    #
    # @param ref [String]
    # @param columns [Array<String>, Array<Hash>, Array<Symbol>]
    # @param name [String, nil]
    # @param display_name [String, nil]
    # @param style [String, Hash, nil]
    # @param opts [Hash]
    # @return [Hash]
    #: (String ref, columns: untyped, ?name: String?, ?display_name: String?, ?style: (String | Hash[Symbol, untyped])?, **untyped opts) -> Hash[Symbol, untyped]
    def self.normalize_table_options(ref, columns:, name: nil, display_name: nil, style: nil, **opts)
      opts = validate_allowed_keywords(opts, allowed: TABLE_KEYS, context: "table") unless opts.empty?
      tbl = { ref: ref }
      cols = columns.is_a?(Array) ? columns : [columns]
      tbl[:columns] = cols.map do |c|
        if c.is_a?(Hash)
          col = validate_allowed_keywords(c, allowed: TABLE_COLUMN_KEYS, context: "table column")
          col[:name] = col[:name].to_s if col.key?(:name)
          calc_f = col[:calculated_column_formula] || col[:formula]
          col[:calculated_column_formula] = calc_f.to_s if calc_f
          tot_f = col[:totals_row_formula]
          col[:totals_row_formula] = tot_f.to_s if tot_f
          if col.key?(:totals_row_function)
            fn = col[:totals_row_function]
            col[:totals_row_function] = TOTALS_ROW_FUNCTIONS[fn.to_sym] || fn.to_s
          elsif tot_f
            col[:totals_row_function] = "custom"
          end
          col
        else
          c.to_s
        end
      end
      tbl[:name] = name.to_s if name
      tbl[:display_name] = display_name.to_s if display_name
      tbl[:style] = style if style

      # Normalize total row options
      if opts.key?(:totals_row)
        Deprecation.warn("Table option totals_row: is deprecated and will be removed in 0.3.0; use totals_row_count: instead.", uplevel: nil)
        tr = opts.delete(:totals_row)
        tbl[:totals_row_count] = if tr == true
                                   1
                                 elsif tr == false
                                   0
                                 else
                                   tr.to_i
                                 end
      elsif opts.key?(:totals_row_count)
        tbl[:totals_row_count] = opts.delete(:totals_row_count).to_i
      end

      tbl.merge!(opts)
      tbl
    end

    # Converts a cell range (e.g. "A1:B2" or "A1") to an absolute reference format (e.g. "$A$1:$B$2" or "$A$1").
    #
    # @param range [String]
    # @return [String]
    #: (String range) -> String
    def self.absolute_range(range)
      range.gsub(/(?:\$)?([A-Z]+)(?:\$)?(\d+)\b/, '$\1$\2')
    end

    # Normalizes row values: if given a column-keyed Hash, converts to a sparse Array.
    # If already an Array or other non-Hash enumerable, returns as-is without allocations.
    #
    # @param values [Array<Object>, Hash{String, Integer, Symbol => Object}, nil]
    # @return [Array<Object>, nil]
    #: (untyped values) -> untyped
    def self.normalize_row_values(values)
      return values unless values.is_a?(Hash)

      cells_array = []
      values.each do |k, v|
        cells_array[Elements::Cell._column_index(k)] = v
      end
      cells_array
    end

    # Normalizes row styles: if given a Hash of column-keyed styles (including Ranges/Arrays),
    # expands to a sparse Array of styles. If already an Array or nil, returns as-is without allocations.
    #
    # @param styles [untyped]
    # @return [untyped]
    # @raise [ArgumentError] If the Hash looks like an inline style rather than columns mapped to styles.
    #: (untyped styles) -> untyped
    def self.normalize_row_styles(styles)
      return styles unless styles.is_a?(Hash)

      styles_array = []
      styles.each do |k, v|
        check_column_style!(k, v)
        if k.is_a?(Range) || k.is_a?(Array)
          k.each { |idx| styles_array[Elements::Cell._column_index(idx)] = v }
        else
          styles_array[Elements::Cell._column_index(k)] = v
        end
      end
      styles_array
    end

    # Hint for a cell_styles Hash that reads like an inline style.
    INLINE_CELL_STYLES_HINT = "a Hash given to cell_styles maps columns to styles; " \
                              "pass inline styles in an Array, as in cell_styles: [{ bold: true }], " \
                              "or style the whole row with row_style: { bold: true }"

    # Raises when an entry of a cell_styles Hash cannot be a column mapped to a style:
    # a style option name as the key (a column name has at most three letters), or a
    # value that is not a style name, a style index, an inline style, or nil.
    #
    # @param column [Object] The entry's key.
    # @param style [Object] The entry's value.
    # @return [void]
    # @raise [ArgumentError]
    #: (untyped column, untyped style) -> void
    def self.check_column_style!(column, style)
      raise ArgumentError, "#{column.inspect} is a style option, but #{INLINE_CELL_STYLES_HINT}" if StyleBuilder::OPTION_KEYS.include?(column)

      case style
      when nil, String, Symbol, Integer, Hash
        nil
      else
        raise ArgumentError, "#{style.inspect} for column #{column.inspect} is not a style; #{INLINE_CELL_STYLES_HINT}"
      end
    end

    # Style names that select the workbook's default cell format.
    DEFAULT_STYLE_NAMES = [:default, :none, "default", "none"].freeze

    # Returns the candidate closest to +word+ (by DidYouMean), or nil.
    #
    # @param word [String, Symbol]
    # @param candidates [Array<String, Symbol>]
    # @return [String, nil]
    #: (String | Symbol word, Array[String | Symbol] candidates) -> String?
    def self.closest_name(word, candidates)
      return nil unless defined?(DidYouMean::SpellChecker)

      DidYouMean::SpellChecker.new(dictionary: candidates.map(&:to_s)).correct(word.to_s).first
    end

    # Raises ArgumentError when +name+ is a style name that has not been defined.
    # Integers (style indexes), Hashes (inline styles), nil, and DEFAULT_STYLE_NAMES pass.
    #
    # @param name [Object] Style reference given by the caller.
    # @param defined_names [Array<String>, Hash{String => Object}] Defined style names.
    # @return [void]
    # @raise [ArgumentError] if +name+ is an undefined style name.
    #: (untyped name, untyped defined_names) -> void
    def self.check_style_name!(name, defined_names)
      return unless name.is_a?(String) || name.is_a?(Symbol)
      return if DEFAULT_STYLE_NAMES.include?(name) || defined_names.include?(name.to_s)

      user_names = defined_names.to_a.map { |n| n.is_a?(Array) ? n.first : n }.map(&:to_s).reject { |n| n.start_with?("__") }.sort
      message = "Undefined style #{name.inspect}"
      suggestion = closest_name(name, user_names)
      message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
      message << (user_names.empty? ? " (no styles are defined; define one with style(name, ...))" : " (defined styles: #{user_names.map { |n| n.to_sym.inspect }.join(", ")})")
      raise ArgumentError, message
    end

    # Number formats given to Date and Time cell values that have no format of their own.
    DATE_NUMBER_FORMAT = "yyyy-mm-dd"
    TIME_NUMBER_FORMAT = "yyyy-mm-dd hh:mm:ss"

    # Decides whether a Date or Time value styled with +style_builder+ needs a variant of
    # that style carrying the default date or time number format. Without it, a style such
    # as bold: true replaces the date format and Excel shows the bare serial number.
    #
    # @param value [Object] Cell value.
    # @param style_name [String] Name of the cell's style.
    # @param style_builder [StyleBuilder, nil] The style's definition.
    # @return [Array(String, String), nil] Variant style name and number format, or nil.
    #: (untyped value, String style_name, StyleBuilder? style_builder) -> [String, String]?
    def self.date_style_variant(value, style_name, style_builder)
      return nil if style_builder.nil? || style_builder.number_format

      case value
      when Time, DateTime then ["#{style_name}__xlsxrb_time", TIME_NUMBER_FORMAT]
      when Date then ["#{style_name}__xlsxrb_date", DATE_NUMBER_FORMAT]
      end
    end

    # Validates row index and height against Excel limits in strict mode.
    #
    # @param row_index [Integer]
    # @param height [Float, Integer, nil]
    # @param strict_excel_mode [Boolean]
    # @return [void]
    #: (Integer row_index, Float | Integer | nil height, ?strict_excel_mode: bool) -> void
    def self.validate_row_bounds!(row_index, height, strict_excel_mode: true)
      return unless strict_excel_mode

      raise ArgumentError, "Row index #{row_index} exceeds Excel limit of 1,048,576 rows" if row_index >= 1_048_576
      raise ArgumentError, "Row height #{height} must be between 0 and 409 points (Excel limitation)" if height && (height.negative? || height > 409)
    end

    # Compresses a sorted or unsorted collection of integers and/or ranges into minimal disjoint [start, finish] runs.
    # Operates on intervals directly without expanding ranges into individual integer arrays.
    #
    # @param values [Integer, Range, Enumerable, nil]
    # @return [Array<Array(Integer, Integer)>]
    #: (untyped values) -> Array[[Integer, Integer]]
    def self.compress_runs(values)
      intervals = []
      items = values.is_a?(Array) ? values : [values]
      items.each do |item|
        case item
        when Range
          first = item.begin
          last = item.exclude_end? ? item.end - 1 : item.end
          intervals << [first, last] if first <= last
        when Integer
          intervals << [item, item]
        end
      end

      merged = []
      intervals.sort.each do |s, e|
        last = merged.last
        if !last || s > last.last + 1
          merged << [s, e]
        else
          last[1] = [last.last, e].max
        end
      end
      merged
    end

    # Returns minimal disjoint runs within min..max that are NOT present in excluded.
    #
    # @param excluded [Integer, Range, Enumerable, nil]
    # @param min [Integer]
    # @param max [Integer]
    # @return [Array<Array(Integer, Integer)>]
    #: (untyped excluded, Integer min, Integer max) -> Array[[Integer, Integer]]
    def self.complement_runs(excluded, min, max)
      runs = []
      start_pt = min
      compress_runs(excluded).each do |e_start, e_end|
        if e_end >= start_pt && e_start <= max
          runs << [start_pt, e_start - 1] if e_start > start_pt
          start_pt = e_end + 1
        end
      end
      runs << [start_pt, max] if start_pt <= max
      runs
    end

    # Builds an A1-style reference from a column interval [col_start, col_end] (0-based)
    # and a row interval [row_start, row_end] (0-based row index).
    #
    # @param col_run [Array(Integer, Integer)]
    # @param row_run [Array(Integer, Integer)]
    # @return [String]
    #: (Array[Integer] col_run, Array[Integer] row_run) -> String
    def self.area_ref(col_run, row_run)
      c1, c2 = col_run
      r1, r2 = row_run
      ref1 = "#{Elements::Cell._column_letter(c1)}#{r1 + 1}"
      c1 == c2 && r1 == r2 ? ref1 : "#{ref1}:#{Elements::Cell._column_letter(c2)}#{r2 + 1}"
    end

    # Combines column intervals and row intervals into chunked space-delimited sqref strings
    # respecting the maximum reference limit per dataValidation tag (default 32,767).
    #
    # @param col_runs [Array<Array(Integer, Integer)>]
    # @param row_runs [Array<Array(Integer, Integer)>]
    # @param max_per_validation [Integer]
    # @return [Array<String>]
    # @raise [ArgumentError] if a run falls outside the Excel grid.
    #: (Array[Array[Integer]] col_runs, Array[Array[Integer]] row_runs, ?Integer max_per_validation) -> Array[String]
    def self.chunked_sqrefs(col_runs, row_runs, max_per_validation = MAX_REFS_PER_VALIDATION)
      validate_runs!(row_runs, MAX_ROW, "Row", "rows")
      validate_runs!(col_runs, MAX_COLUMN, "Column", "columns")
      refs = col_runs.flat_map { |col_run| row_runs.map { |row_run| area_ref(col_run, row_run) } }
      refs.each_slice(max_per_validation).map { |chunk| chunk.join(" ") }
    end

    # Raises if any [start, finish] run lies outside 0...limit.
    #
    # @param runs [Array<Array(Integer, Integer)>]
    # @param limit [Integer] Number of valid indices (e.g. MAX_ROW).
    # @param label [String] Capitalized axis name for the error message.
    # @param plural [String] Plural axis name for the error message.
    # @return [void]
    #: (Array[Array[Integer]] runs, Integer limit, String label, String plural) -> void
    def self.validate_runs!(runs, limit, label, plural)
      runs.each do |first, last|
        bad = first.negative? ? first : last
        next if bad.between?(0, limit - 1)

        raise ArgumentError, "#{label} index #{bad} is out of range: #{plural} are 0-based and must be between 0 and #{limit - 1}"
      end
    end

    # Quotes a sheet name for use in formula and defined name references, escaping single quotes with double single quotes.
    #
    # @param sheet_name [String, Object]
    # @return [String]
    #: (untyped sheet_name) -> String
    def self.quote_sheet_name(sheet_name)
      "'#{sheet_name.to_s.gsub("'", "''")}'"
    end

    # Converts a cell reference, rectangular cell range, column range, or row range to absolute $ form.
    # Returns nil if the input is not a coordinate or range.
    #
    # @param ref [String]
    # @return [String, nil]
    #: (String ref) -> String?
    def self.format_absolute_reference(ref)
      u = ref.upcase
      case u
      when /\A\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?\z/
        absolute_range(u)
      when /\A\$?([A-Z]{1,3}):\$?([A-Z]{1,3})\z/, /\A\$?(\d+):\$?(\d+)\z/
        "$#{Regexp.last_match(1)}:$#{Regexp.last_match(2)}"
      end
    end

    # Normalizes defined name value, auto-formatting bare coordinates and ranges with sheet quotes and absolute dollar references.
    # Leaves constants, formulas, and already-qualified references untouched.
    #
    # @param value [Object, nil]
    # @param sheet [String, nil]
    # @param col [Integer, String, nil]
    # @param rows [Integer, Range, nil]
    # @param range [String, nil]
    # @return [String]
    #: (?untyped value, ?sheet: untyped, ?columns: untyped, ?rows: untyped, ?range: untyped) -> String
    def self.normalize_defined_name_value(value = nil, sheet: nil, columns: nil, rows: nil, range: nil)
      if range
        value = range
      elsif columns || rows
        c_letter = Elements::Cell._column_letter(columns ? Elements::Cell._column_index(columns) : 0)
        value = if rows.is_a?(Range)
                  r1 = rows.begin
                  r2 = rows.exclude_end? ? rows.end - 1 : rows.end
                  "$#{c_letter}$#{r1 + 1}:$#{c_letter}$#{r2 + 1}"
                elsif rows
                  "$#{c_letter}$#{rows + 1}"
                else
                  "$#{c_letter}:$#{c_letter}"
                end
      end

      str = value.to_s
      abs = format_absolute_reference(str)
      if abs
        sheet ? "#{quote_sheet_name(sheet)}!#{abs}" : abs
      else
        str
      end
    end

    # Normalizes print titles repeating row specification to an Excel range string (e.g. "1:2").
    # Accepts 0-based Integer, 0-based Range, or 1-based Excel range string.
    #
    # @param rows [Integer, Range, String, nil]
    # @return [String, nil]
    #: (untyped rows) -> String?
    def self.normalize_print_titles_rows(rows)
      return nil if rows.nil?

      case rows
      when Integer
        "#{rows + 1}:#{rows + 1}"
      when Range
        r1 = rows.begin
        r2 = rows.exclude_end? ? rows.end - 1 : rows.end
        "#{r1 + 1}:#{r2 + 1}"
      else
        rows.to_s
      end
    end

    # Normalizes print titles repeating column specification to an Excel range string (e.g. "A:B").
    # Accepts 0-based Integer, Symbol, Range, or Excel column range string.
    #
    # @param columns [Integer, Symbol, Range, String, nil]
    # @return [String, nil]
    #: (untyped columns) -> String?
    def self.normalize_print_titles_columns(columns)
      return nil if columns.nil?

      case columns
      when Integer, Symbol
        letter = Elements::Cell._column_letter(Elements::Cell._column_index(columns))
        "#{letter}:#{letter}"
      when Range
        c1 = Elements::Cell._column_letter(Elements::Cell._column_index(columns.begin))
        c2_val = columns.exclude_end? ? Elements::Cell._column_index(columns.end) - 1 : Elements::Cell._column_index(columns.end)
        c2 = Elements::Cell._column_letter(c2_val)
        "#{c1}:#{c2}"
      else
        s = columns.to_s
        s.include?(":") ? s : "#{s}:#{s}"
      end
    end

    # Normalizes data validation arguments (sqref, coordinate targeting, list arrays, input/error message inference).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [DataValidationBuilder]
    # @return [Array<Hash>]
    #: (?String? sqref, **untyped opts) ?{ (DataValidationBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_data_validation(sqref = nil, **opts)
      if block_given?
        builder = Xlsxrb::DataValidationBuilder.new(sqref, **opts)
        yield builder
        opts = builder.to_h
      else
        opts = opts.dup
      end
      sqref = opts.delete(:sqref) || sqref
      normalize_deprecated_dv_options!(opts)

      list_val = opts.delete(:list)
      if list_val.is_a?(Array)
        opts[:type] ||= "list"
        opts[:formula1] ||= %("#{list_val.join(",")}")
      end

      # ST_Xstring conversion for newlines in prompt and error messages
      opts[:prompt] = opts[:prompt].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:prompt]
      opts[:error] = opts[:error].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:error]
      opts[:prompt_title] = opts[:prompt_title].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:prompt_title]
      opts[:error_title] = opts[:error_title].to_s.gsub(/\r\n|\r|\n/, "_x000a_") if opts[:error_title]

      # Auto-infer show_input_message / show_error_message
      opts[:show_input_message] = true if !opts.key?(:show_input_message) && (!opts[:prompt].nil? || !opts[:prompt_title].nil?)
      opts[:show_error_message] = true if !opts.key?(:show_error_message) && (!opts[:error].nil? || !opts[:error_title].nil?)

      # Determine sqrefs
      sqrefs = []
      has_coords = opts.key?(:columns) || opts.key?(:rows)
      if sqref.nil? && has_coords
        cols_val = opts.delete(:columns)
        raw_cols = cols_val || 0

        rows_val = opts.delete(:rows)
        raw_rows = rows_val || (0...Xlsxrb::MAX_ROW)

        except_rows = opts.delete(:except_rows)

        col_indices = normalize_column_indices(raw_cols)
        col_runs = compress_runs(col_indices)
        row_runs = compress_runs(raw_rows)
        row_runs = row_runs.flat_map { |s, e| complement_runs(except_rows, s, e) } if except_rows
        sqrefs = chunked_sqrefs(col_runs, row_runs)
      elsif sqref
        opts.delete(:columns)
        opts.delete(:rows)
        opts.delete(:except_rows)
        str_sqref = sqref.to_s
        refs = str_sqref.split
        sqrefs = if refs.size > Xlsxrb::MAX_REFS_PER_VALIDATION
                   refs.each_slice(Xlsxrb::MAX_REFS_PER_VALIDATION).map { |chunk| chunk.join(" ") }
                 else
                   [str_sqref]
                 end
      end

      raise ArgumentError, "data validation sqref or coordinates (columns/rows) must be provided" if sqrefs.empty?

      opts = validate_strict_keywords(Xlsxrb::Elements::DataValidation, opts)
      sqrefs.map { |ref| opts.merge(sqref: ref) }
    end

    # Normalizes deprecated data validation option aliases with deprecation warnings.
    #: (Hash[untyped, untyped] opts) -> void
    def self.normalize_deprecated_dv_options!(opts)
      {
        show_drop_down: :hide_drop_down,
        error_message: :error,
        prompt_message: :prompt
      }.each do |old_key, new_key|
        next unless opts.key?(old_key)

        legacy = opts.delete(old_key)
        next if opts.key?(new_key)

        Deprecation.warn(
          "data_validation option :#{old_key} is deprecated and will be removed in 0.3.0; use :#{new_key} instead."
        )
        opts[new_key] = legacy
      end
    end
    private_class_method :normalize_deprecated_dv_options!

    CF_OPERATORS = {
      greater_than: "greaterThan",
      less_than: "lessThan",
      equal: "equal",
      not_equal: "notEqual",
      greater_than_or_equal: "greaterThanOrEqual",
      less_than_or_equal: "lessThanOrEqual",
      between: "between",
      not_between: "notBetween",
      contains_text: "containsText",
      not_contains: "notContains",
      begins_with: "beginsWith",
      ends_with: "endsWith"
    }.freeze

    CF_TYPES = {
      cell_is: "cellIs",
      expression: "expression",
      color_scale: "colorScale",
      data_bar: "dataBar",
      icon_set: "iconSet",
      above_average: "aboveAverage",
      top10: "top10",
      duplicate_values: "duplicateValues",
      unique_values: "uniqueValues",
      contains_text: "containsText",
      not_contains_text: "notContainsText",
      begins_with: "beginsWith",
      ends_with: "endsWith",
      contains_blanks: "containsBlanks",
      not_contains_blanks: "notContainsBlanks",
      contains_errors: "containsErrors",
      not_contains_errors: "notContainsErrors",
      time_period: "timePeriod"
    }.freeze

    CF_TIME_PERIODS = {
      today: "today",
      yesterday: "yesterday",
      tomorrow: "tomorrow",
      last7_days: "last7Days",
      last_7_days: "last7Days",
      this_month: "thisMonth",
      last_month: "lastMonth",
      next_month: "nextMonth",
      this_week: "thisWeek",
      last_week: "lastWeek",
      next_week: "nextWeek"
    }.freeze

    CF_ICON_SETS = {
      three_arrows: "3Arrows",
      three_arrows_gray: "3ArrowsGray",
      three_flags: "3Flags",
      three_traffic_lights1: "3TrafficLights1",
      three_traffic_lights2: "3TrafficLights2",
      three_signs: "3Signs",
      three_symbols: "3Symbols",
      three_symbols2: "3Symbols2",
      four_arrows: "4Arrows",
      four_arrows_gray: "4ArrowsGray",
      four_red_to_black: "4RedToBlack",
      four_rating: "4Rating",
      four_traffic_lights: "4TrafficLights",
      five_arrows: "5Arrows",
      five_arrows_gray: "5ArrowsGray",
      five_rating: "5Rating",
      five_quarters: "5Quarters"
    }.freeze

    # Extracts a differential format (dxf) hash from a conditional formatting rule hash.
    # Mutates the rule hash by deleting extracted font and fill keys.
    #
    # @param rule [Hash]
    # @return [Hash, nil]
    #: (Hash[Symbol, untyped] rule) -> Hash[Symbol, untyped]?
    def self.extract_dxf_from_rule!(rule)
      font = (rule.delete(:font) || {}).dup
      font[:color] = rule.delete(:font_color) if rule.key?(:font_color)
      font[:bold] = rule.delete(:bold) if rule.key?(:bold)
      font[:italic] = rule.delete(:italic) if rule.key?(:italic)
      font[:underline] = rule.delete(:underline) if rule.key?(:underline)
      font[:size] = rule.delete(:font_size) if rule.key?(:font_size)
      font[:name] = rule.delete(:font_name) if rule.key?(:font_name)

      fill = (rule.delete(:fill) || {}).dup
      if rule.key?(:fill_color)
        fill[:pattern] = "solid"
        fill[:fg_color] = rule.delete(:fill_color)
      end

      dxf = {}
      dxf[:font] = font unless font.empty?
      dxf[:fill] = fill unless fill.empty?
      dxf.empty? ? nil : dxf
    end

    # Normalizes conditional format arguments (sqref, coordinate targeting, types, operators, color scales, icon sets).
    #
    # @param sqref [String, nil]
    # @param opts [Hash]
    # @yield [ConditionalFormatBuilder]
    # @return [Array<Hash>]
    #: (?String? sqref, **untyped opts) ?{ (ConditionalFormatBuilder) -> void } -> Array[Hash[Symbol, untyped]]
    def self.normalize_conditional_format(sqref = nil, **opts)
      if block_given?
        builder = ConditionalFormatBuilder.new(sqref, **opts)
        yield builder
        opts = builder.to_h
      else
        opts = opts.empty? ? {} : validate_allowed_keywords(opts, allowed: CONDITIONAL_FORMAT_KEYS, context: "conditional_format")
      end
      sqref = opts.delete(:sqref) || sqref

      # Determine sqrefs
      sqrefs = []
      has_coords = opts.key?(:columns) || opts.key?(:rows)
      if sqref.nil? && has_coords
        cols_val = opts.delete(:columns)
        raw_cols = cols_val || 0

        rows_val = opts.delete(:rows)
        raw_rows = rows_val || (0...Xlsxrb::MAX_ROW)

        except_rows = opts.delete(:except_rows)

        col_indices = normalize_column_indices(raw_cols)
        col_runs = compress_runs(col_indices)
        row_runs = compress_runs(raw_rows)
        row_runs = row_runs.flat_map { |s, e| complement_runs(except_rows, s, e) } if except_rows
        sqrefs = chunked_sqrefs(col_runs, row_runs)
      elsif sqref
        opts.delete(:columns)
        opts.delete(:rows)
        opts.delete(:except_rows)
        str_sqref = sqref.to_s
        refs = str_sqref.split
        sqrefs = if refs.size > Xlsxrb::MAX_REFS_PER_VALIDATION
                   refs.each_slice(Xlsxrb::MAX_REFS_PER_VALIDATION).map { |chunk| chunk.join(" ") }
                 else
                   [str_sqref]
                 end
      end

      raise ArgumentError, "conditional format sqref or coordinates (columns/rows) must be provided" if sqrefs.empty?

      # Normalize time_period if provided
      if opts.key?(:time_period) && opts[:time_period]
        tp = opts[:time_period]
        opts[:time_period] = CF_TIME_PERIODS[tp.to_sym] || tp.to_s
      end

      # Infer rule type if not explicitly provided
      if opts[:type].nil?
        if opts[:time_period]
          opts[:type] = :time_period
        elsif opts[:rank]
          opts[:type] = :top10
        elsif !opts[:above_average].nil? || !opts[:equal_average].nil? || opts[:std_dev]
          opts[:type] = :above_average
        elsif opts[:text]
          opts[:type] = :contains_text
        end
      end

      type_str = opts[:type].to_s
      # Normalize color_scale
      if opts.key?(:color_scale) || type_str == "colorScale" || type_str == "color_scale"
        cs = (opts[:color_scale] || {}).dup
        colors = cs[:colors] || opts.delete(:colors)
        if colors.is_a?(Array)
          colors = colors.map do |c|
            c.is_a?(String) && c =~ /\A[0-9A-Fa-f]{6}\z/ ? "FF#{c.upcase}" : c
          end
          cs[:colors] = colors
          if !cs.key?(:cfvo) || cs[:cfvo].nil?
            cs[:cfvo] = if colors.size == 2
                          [{ type: "min" }, { type: "max" }]
                        else
                          [{ type: "min" }, { type: "percent", val: "50" }, { type: "max" }]
                        end
          end
        end
        opts[:color_scale] = cs unless cs.empty?
      end

      # Normalize icon_set
      if opts.key?(:icon_set) || type_str == "iconSet" || type_str == "icon_set"
        is = (opts[:icon_set] || {}).dup
        style_name = is[:icon_set] || opts.delete(:icon_style) || is[:icon_style]
        if style_name
          mapped_style = CF_ICON_SETS[style_name.to_sym] || style_name.to_s
          is[:icon_set] = mapped_style
          if !is.key?(:cfvo) || is[:cfvo].nil?
            is[:cfvo] = if mapped_style.start_with?("4")
                          [
                            { type: "percent", val: "0" },
                            { type: "percent", val: "25" },
                            { type: "percent", val: "50" },
                            { type: "percent", val: "75" }
                          ]
                        elsif mapped_style.start_with?("5")
                          [
                            { type: "percent", val: "0" },
                            { type: "percent", val: "20" },
                            { type: "percent", val: "40" },
                            { type: "percent", val: "60" },
                            { type: "percent", val: "80" }
                          ]
                        else
                          [
                            { type: "percent", val: "0" },
                            { type: "percent", val: "33" },
                            { type: "percent", val: "67" }
                          ]
                        end
          end
        end
        opts[:icon_set] = is unless is.empty?
      end

      sqrefs.map { |ref| opts.merge(sqref: ref) }
    end

    FORBIDDEN_SHEET_CHARS = %r{[\\/?*\[\]:]|[\x00-\x08\x0B\x0C\x0E-\x1F]}
    MAX_SHEET_NAME_LENGTH = 31

    MAX_CELL_TEXT_LENGTH = 32_767

    # Raises ArgumentError if +text+ is longer than a cell holds: 32,767 UTF-16 code units,
    # as Excel counts it (ADR 0011). Text of N UTF-16 code units has at least N bytes, so
    # callers on hot paths call this only for text longer than MAX_CELL_TEXT_LENGTH bytes,
    # which bytesize tells in O(1).
    #
    # @param text [String]
    # @return [void]
    # @raise [ArgumentError]
    #: (String text) -> void
    def self.check_cell_text_length!(text)
      length = Ooxml::Utils.utf16_length(text)
      return if length <= MAX_CELL_TEXT_LENGTH

      raise ArgumentError, "Cell text length #{length} exceeds Excel limit of 32,767 characters, counted in UTF-16 code units as Excel does"
    end

    # Cuts +text+ to the whole characters that fit in a cell: 32,767 UTF-16 code units, as
    # Excel counts them (ADR 0011). Text of 32,767 bytes or fewer always fits and is returned
    # as is, so most text is not counted. Longer text is returned as a new UTF-8 String.
    #
    # @param text [String]
    # @return [String]
    #: (String text) -> String
    def self.truncate_cell_text(text)
      return text if text.bytesize <= MAX_CELL_TEXT_LENGTH

      units = text.encode(Encoding::UTF_16LE).byteslice(0, MAX_CELL_TEXT_LENGTH * 2) #: String
      # A cut between the two code units of a character leaves a lone high surrogate.
      units = units.byteslice(0, units.bytesize - 2) unless units.valid_encoding? #: String
      units.encode(Encoding::UTF_8)
    end

    # Sanitizes a worksheet name to ensure it conforms to Excel constraints within 31 characters.
    # Replaces forbidden characters (\ / ? * [ ] : and control characters),
    # replaces leading/trailing apostrophes, and replaces reserved 'History' with 'History_'.
    #
    # @param name [Object] Desired worksheet name.
    # @param replace_char [String] Replacement character for invalid characters.
    # @return [String] Excel-compliant worksheet name.
    #: (untyped name, ?replace_char: String) -> String
    def self.sanitize_sheet_name(name, replace_char: "_")
      valid_replace = replace_char.instance_of?(String) &&
                      !replace_char.match?(FORBIDDEN_SHEET_CHARS) &&
                      !replace_char.include?("'") &&
                      !replace_char.match?(/\s/) &&
                      Ooxml::Utils.utf16_length(replace_char) <= 1
      unless valid_replace
        Deprecation.warn(
          "Invalid replace_char #{replace_char.inspect} in Xlsxrb.sanitize_sheet_name is deprecated and will raise ArgumentError in 0.3.0; pass a single valid character or \"\".",
          uplevel: nil
        )
      end

      raw = name.to_s.strip
      str = raw.gsub(FORBIDDEN_SHEET_CHARS, replace_char)
      str = str.sub(/\A'+/) { replace_char * Regexp.last_match(0).length }

      # Excel counts the limit in UTF-16 code units (ADR 0011); keep whole characters.
      units = 0
      base = str.each_char.take_while { |char| (units += Ooxml::Utils.utf16_length(char)) <= MAX_SHEET_NAME_LENGTH }.join
      base = base.rstrip
      base = base.sub(/'+\z/) { replace_char * Regexp.last_match(0).length }
      return "Sheet" if base.empty?

      suffix = replace_char.empty? ? "_" : replace_char
      return "#{base}#{suffix}" if base.casecmp?("History")

      base
    end

    # Normalizes and validates keyword options for {Elements::SheetProperties} alongside sheet visibility keys.
    #
    # @param opts [Hash] Raw keyword options from +sheet+, +sheet_properties+, or +sheet_properties=+.
    # @param valid_states [Array<Symbol>] Allowed worksheet visibility states.
    # @return [Array(Symbol?, Hash{Symbol => Object})] Normalized state override (if any) and validated property hash.
    # @raise [ArgumentError] If +:state+ is invalid or any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts, valid_states: Array[Symbol]) -> [Symbol?, Hash[Symbol, untyped]]
    def self.normalize_sheet_properties_options(opts, valid_states:)
      new_state = nil #: Symbol?
      prop_opts = {} #: Hash[Symbol, untyped]
      opts.each do |k, v|
        sym = k.to_sym
        if sym == :state
          val = v.to_sym
          raise ArgumentError, "Invalid sheet state ':#{val}'. Allowed states are :visible, :hidden, :very_hidden" unless valid_states.include?(val)

          new_state = val
        elsif sym == :hidden
          new_state = v ? :hidden : :visible
        else
          prop_opts[sym] = v
        end
      end

      [new_state, Elements::StrictKeywords.normalize(Elements::SheetProperties, prop_opts)]
    end

    OUTLINE_PROPERTY_KEYS = %i[summary_below summary_right show_outline_symbols apply_styles].freeze
    SORT_STATE_KEYS = %i[ref sort_conditions conditions column_sort case_sensitive sort_method].freeze
    SPARKLINE_GROUP_KEYS = %i[
      type color_series color_negative color_axis color_markers color_first color_last
      color_high color_low sparklines display_empty_cells_as markers high low first
      last negative manual_max manual_min line_weight display_empty max min
    ].freeze
    DEFAULT_FONT_KEYS = %i[name size sz family charset scheme color bold italic strike underline].freeze
    TABLE_KEYS = %i[
      id ref columns name display_name style style_info totals_row totals_row_count totals_row_shown
      header_row_count published comment insert_row insert_row_shift
      header_row_dxf_id data_dxf_id totals_row_dxf_id
      header_row_border_dxf_id table_border_dxf_id totals_row_border_dxf_id
      header_row_cell_style totals_row_cell_style connection_id table_type
      auto_filter show_first_column show_last_column show_row_stripes show_column_stripes
    ].freeze
    TABLE_COLUMN_KEYS = %i[
      id name unique_name formula data_formula calculated_column_formula totals_row_formula
      totals_row_function totals_row_label data_dxf_id totals_row_dxf_id header_row_dxf_id
      data_cell_style header_row_cell_style totals_row_cell_style
    ].freeze
    CONDITIONAL_FORMAT_KEYS = %i[
      sqref columns rows except_rows type operator formula formulas priority dxf dxf_id format_id
      font fill fill_color font_color bold italic underline font_name font_size stop_if_true
      above_average equal_average std_dev rank percent bottom text time_period
      color_scale colors data_bar color icon_set icon_style pivot
    ].freeze
    PIVOT_TABLE_KEYS = %i[
      source_ref row_fields data_fields col_fields column_fields dest_ref destination ref name
      field_names items fields field_attrs cache cache_id sheet
      data_caption data_on_rows row_grand_totals col_grand_totals compact outline show_headers
      source_name grand_total_caption error_caption show_error missing_caption show_missing
      tag indent published created_version updated_version min_refreshable_version pivot_table_style
      cache_save_data cache_enable_refresh cache_refreshed_by cache_refreshed_version
      cache_created_version cache_record_count cache_optimize_memory
      row_page_count col_page_count column_page_count
      first_header_row first_data_row first_data_col
      apply_number_formats apply_border_formats apply_font_formats
      apply_pattern_formats apply_alignment_formats apply_width_height_formats
      multiple_field_filters show_drill show_data_tips enable_drill show_member_property_tips
      item_print_titles field_print_titles preserve_formatting page_over_then_down page_wrap
      compact_data outline_data show_multiple_label show_data_drop_down
      edit_data disable_field_list visual_totals print_drill
    ].freeze
    IMAGE_KEYS = %i[
      file_data ext from_column from_col from_row to_column to_col to_row
      from_column_offset from_col_off from_row_offset from_row_off
      to_column_offset to_col_off to_row_offset to_row_off
      edit_as published macro name description title hidden no_change_aspect no_crop
      alpha_mod_fix src_rect rotation line_color line_width locks_with_sheet prints_with_sheet
    ].freeze
    SHAPE_KEYS = %i[
      preset text name description title hidden macro textlink f_locks_text no_grp no_rot
      fill_color fill_alpha fill_color_transforms no_fill gradient_fill pattern_fill
      line_color line_alpha line_color_transforms line_width no_line line_dash line_custom_dash
      line_cap line_align line_compound line_join line_miter_limit head_end tail_end rotation
      text_wrap text_anchor text_vert_overflow text_horz_overflow text_spc_first_last_para
      text_num_col text_spc_col text_rtl_col text_from_word_art text_upright text_compat_ln_spc
      text_force_aa text_warp text_vertical text_insets text_rot adjust_values text_font
      text_end_para_rpr text_def_rpr text_align text_font_align text_def_tab_sz text_indent
      text_anchor_ctr text_spacing text_rtl text_ea_ln_brk text_latin_ln_brk text_hanging_punct
      text_tab_stops text_bullet text_level text_paragraphs autofit
      outer_shadow inner_shadow glow soft_edge reflection blur
      from_column from_col from_row to_column to_col to_row
      from_column_offset from_col_off from_row_offset from_row_off
      to_column_offset to_col_off to_row_offset to_row_off
      edit_as published locks_with_sheet prints_with_sheet
    ].freeze
    CHART_KEYS = %i[
      type title title_overlay title_font title_fill_color title_no_fill title_line_color
      title_line_width title_line_dash title_rotation auto_title_deleted pivot_fmts
      cat_ref val_ref series legend data_labels
      cat_axis_title val_axis_title
      cat_axis_title_font cat_axis_title_fill cat_axis_title_no_fill
      cat_axis_title_line_color cat_axis_title_line_width cat_axis_title_line_dash cat_axis_title_rotation
      val_axis_title_font val_axis_title_fill val_axis_title_no_fill
      val_axis_title_line_color val_axis_title_line_width val_axis_title_line_dash val_axis_title_rotation
      cat_axis_tick_lbl_pos val_axis_tick_lbl_pos
      cat_axis_major_gridlines val_axis_major_gridlines
      cat_axis_minor_gridlines val_axis_minor_gridlines
      cat_axis_delete val_axis_delete
      cat_axis_orientation val_axis_orientation
      cat_axis_num_fmt val_axis_num_fmt
      cat_axis_major_tick_mark cat_axis_minor_tick_mark
      val_axis_major_tick_mark val_axis_minor_tick_mark
      cat_axis_crosses val_axis_crosses cat_axis_crosses_at val_axis_crosses_at
      cat_axis_tick_lbl_skip cat_axis_tick_mark_skip cat_axis_lbl_offset
      cat_axis_auto cat_axis_lbl_algn cat_axis_no_multi_lvl_lbl
      val_axis_cross_between val_axis_major_unit val_axis_minor_unit
      cat_axis_scaling_max cat_axis_scaling_min val_axis_scaling_max val_axis_scaling_min
      cat_axis_log_base val_axis_log_base val_axis_disp_units
      gap_width gap_depth overlap first_slice_ang first_slice_angle hole_size smooth marker
      scatter_style radar_style bar_shape bubble_3d bubble_scale show_neg_bubbles
      size_represents wireframe grouping bar_dir vary_colors style rounded_corners view_3d
      cat_axis_pos val_axis_pos name description frame_title frame_hidden frame_macro frame_no_grp
      from_column from_col from_row to_column to_col to_row
      from_column_offset from_col_off from_row_offset from_row_off
      to_column_offset to_col_off to_row_offset to_row_off
      edit_as published locks_with_sheet prints_with_sheet
      plot_vis_only disp_blanks_as show_d_lbls_over_max data_table
      plot_area_fill plot_area_no_fill plot_area_line_color plot_area_line_width
      plot_area_line_dash plot_area_layout
      floor side_wall back_wall drop_lines hi_low_lines ser_lines up_down_bars band_fmts
      of_pie_type split_type split_pos cust_split second_pie_size
      cat_axis_label_rotation val_axis_label_rotation cat_axis_font val_axis_font
      cat_axis_line_color cat_axis_line_width cat_axis_line_dash
      val_axis_line_color val_axis_line_width val_axis_line_dash
      cat_axis_fill cat_axis_no_fill val_axis_fill val_axis_no_fill
      cat_axis_type cat_axis_base_time_unit cat_axis_major_time_unit cat_axis_minor_time_unit
      cat_axis_major_unit cat_axis_minor_unit
      chart_fill chart_no_fill chart_line_color chart_line_width chart_line_dash
      protection print_settings chart_font
      secondary_value_axis secondary_axis category_axis value_axis series_axis
      plot_area chart_space view3d plot_visible_only display_blanks_as show_legend_key
      sec_val_axis_delete sec_val_axis_orientation sec_val_axis_log_base
      sec_val_axis_scaling_max sec_val_axis_scaling_min sec_val_axis_pos
      sec_val_axis_major_gridlines sec_val_axis_minor_gridlines sec_val_axis_title sec_val_axis_num_fmt
      sec_val_axis_title_font sec_val_axis_title_fill sec_val_axis_title_no_fill
      sec_val_axis_title_line_color sec_val_axis_title_line_width sec_val_axis_title_line_dash sec_val_axis_title_rotation
      sec_val_axis_major_tick_mark sec_val_axis_minor_tick_mark sec_val_axis_tick_lbl_pos
      sec_val_axis_line_color sec_val_axis_fill sec_val_axis_no_fill
      sec_val_axis_line_dash sec_val_axis_line_width sec_val_axis_label_rotation sec_val_axis_font
      sec_val_axis_crosses sec_val_axis_crosses_at sec_val_axis_cross_between
      sec_val_axis_major_unit sec_val_axis_minor_unit sec_val_axis_disp_units
      ser_axis_orientation ser_axis_delete ser_axis_pos
      ser_axis_major_tick_mark ser_axis_minor_tick_mark ser_axis_tick_lbl_pos
      ser_axis_tick_lbl_skip ser_axis_tick_mark_skip
    ].freeze

    HEADER_FOOTER_IMAGE_POSITIONS = {
      left_header: "LH",
      center_header: "CH",
      right_header: "RH",
      left_footer: "LF",
      center_footer: "CF",
      right_footer: "RF",
      left_header_even: "LHEVEN",
      center_header_even: "CHEVEN",
      right_header_even: "RHEVEN",
      left_footer_even: "LFEVEN",
      center_footer_even: "CFEVEN",
      right_footer_even: "RFEVEN",
      left_header_first: "LHFIRST",
      center_header_first: "CHFIRST",
      right_header_first: "RHFIRST",
      left_footer_first: "LFFIRST",
      center_footer_first: "CFFIRST",
      right_footer_first: "RFFIRST",
      "LH" => "LH",
      "CH" => "CH",
      "RH" => "RH",
      "LF" => "LF",
      "CF" => "CF",
      "RF" => "RF",
      "LHEVEN" => "LHEVEN",
      "CHEVEN" => "CHEVEN",
      "RHEVEN" => "RHEVEN",
      "LFEVEN" => "LFEVEN",
      "CFEVEN" => "CFEVEN",
      "RFEVEN" => "RFEVEN",
      "LHFIRST" => "LHFIRST",
      "CHFIRST" => "CHFIRST",
      "RHFIRST" => "RHFIRST",
      "LFFIRST" => "LFFIRST",
      "CFFIRST" => "CFFIRST",
      "RFFIRST" => "RFFIRST"
    }.each_value(&:freeze).freeze

    # Normalizes a header/footer VML image specification into a canonical Hash.
    #
    # A String +data+ is always treated as raw binary image bytes and never as a file path (ADR 0012).
    #
    # @param data [String] Non-empty raw binary image bytes.
    # @param position [Symbol, String] Header/footer slot (:left_header, :center_header, :right_header,
    #   :left_footer, :center_footer, :right_footer, *_even, *_first, or OOXML codes like "LH").
    # @param ext [String, Symbol] Image extension (e.g. "png", "jpg", "emf").
    # @return [Hash{Symbol => String}]
    # @raise [ArgumentError] If +data+ is empty/non-String or +position+ is invalid.
    #: (String data, ?position: Symbol | String, ?ext: String | Symbol) -> Hash[Symbol, String]
    def self.normalize_header_footer_image(data, position: :left_header, ext: "png")
      raise ArgumentError, "header_footer_image data must be a non-empty String of binary image bytes" unless data.is_a?(String) && !data.empty?

      canonical_pos = if position.is_a?(Symbol)
                        HEADER_FOOTER_IMAGE_POSITIONS[position]
                      elsif position.is_a?(String)
                        HEADER_FOOTER_IMAGE_POSITIONS[position.upcase]
                      end
      canonical_pos ||= begin
        allowed = HEADER_FOOTER_IMAGE_POSITIONS.keys.grep(Symbol).map(&:inspect).join(", ")
        raise ArgumentError, "Invalid header_footer_image position: #{position.inspect}. Allowed positions: #{allowed}"
      end

      raw_ext = ext.to_s.downcase.delete_prefix(".")
      raw_ext = "png" if raw_ext.empty?
      content_type = case raw_ext
                     when "png" then "image/png"
                     when "jpg", "jpeg" then "image/jpeg"
                     when "gif" then "image/gif"
                     when "emf" then "image/x-emf"
                     when "wmf" then "image/x-wmf"
                     else "application/octet-stream"
                     end

      {
        position: canonical_pos,
        extension: raw_ext,
        data: data.b,
        content_type: content_type
      }
    end

    # Symbolizes keys and validates +opts+ against an {Elements::StrictKeywords} metadata class.
    #
    # @param klass [Class] Target Elements metadata class.
    # @param opts [Hash] Raw keyword options.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Class klass, Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.validate_strict_keywords(klass, opts)
      Elements::StrictKeywords.normalize(klass, opts.transform_keys(&:to_sym))
    end

    # Symbolizes keys and validates that every key in +opts+ belongs to +allowed+.
    #
    # @param opts [Hash] Raw keyword options.
    # @param allowed [Array<Symbol>] Permitted keyword symbols.
    # @param context [String] Context label used in error messages.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts, allowed: Array[Symbol], context: String) -> Hash[Symbol, untyped]
    def self.validate_allowed_keywords(opts, allowed:, context:)
      sym_opts = opts.transform_keys(&:to_sym)
      sym_opts.each_key do |key|
        next if allowed.include?(key)

        message = "unknown keyword: #{key.inspect} for #{context}"
        suggestion = closest_name(key, allowed)
        message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
        raise ArgumentError, message
      end
      sym_opts
    end

    # Normalizes and validates keyword options for {Elements::AppProperties}, mapping +:application+ to +:app_name+.
    #
    # @param opts [Hash] Raw application property options.
    # @return [Hash{Symbol => Object}]
    # @raise [ArgumentError] If any unknown keyword is provided.
    #: (Hash[untyped, untyped] opts) -> Hash[Symbol, untyped]
    def self.normalize_app_properties(opts)
      mapped = {} #: Hash[Symbol, untyped]
      opts.each do |k, v|
        sym = k.to_sym
        mapped[sym == :application ? :app_name : sym] = v
      end
      Elements::StrictKeywords.normalize(Elements::AppProperties, mapped)
    end
  end
end
