# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Finds input that makes Excel refuse to open a file (ADR 0051). Each check was made against
  # Excel, and reports only what is a mistake for certain: input without a problem here can still
  # be wrong.
  #
  # @api private
  module ExcelInput # :nodoc:
    # The lengths up to which Excel opens a file, in UTF-16 code units.
    LIMITS = {
      formula: 8192, header_footer: 255, tooltip: 255,
      prompt: 255, prompt_title: 255, error: 255, error_title: 255, font_name: 31, comment: 32_767,
      code_name: 31, protected_range: 255, table_column: 255, name_comment: 255, table_comment: 255, table_label: 32_767, rich_text: 32_767
    }.freeze
    # Up to this many bytes a formula is within its length also with the prefixes of its functions.
    SHORT_FORMULA = 250
    # The largest numbers with which Excel opens a file.
    MAX_TAB_RATIO = 1000
    MAX_BREAKS = 1024
    MAX_PAGES = 32_767
    MAX_LINKS = 65_530
    MAX_ITEM = 255
    MAX_SORT_CONDITIONS = 64
    # The numbers of a filter with which Excel opens a file.
    TOP_ITEMS = (1..500)
    DATE_PARTS = { year: (0..9999), month: (1..12), day: (1..31), hour: (0..23), minute: (0..59), second: (0..59) }.freeze
    # What a filter of a type has to have.
    FILTER_NEEDS = { dynamic: :dynamic_type, top10: :value, icon_filter: :icon_set }.freeze
    # The first characters and the others that the name of a protected range does not have.
    NOT_A_RANGE_NAME = /\A[0-9.?]|[\x00-\x7F&&[^A-Za-z0-9_.\\? ]]/
    # One area of a sheet, or a name, with the name of its sheet.
    ONE_AREA = /\A(?:(?:'(?:[^']|'')++'|[^\s'!"()\[\]{},;+*]++)!)?(?<area>[$]?[A-Za-z]{1,3}[$]?\d++:[$]?[A-Za-z]{1,3}[$]?\d++|[$]?\d++:[$]?\d++|[$]?[A-Za-z]{1,3}:[$]?[A-Za-z]{1,3}|[$]?[A-Za-z]{1,3}[$]\d++|[\p{L}_\\$][\p{L}\p{N}_.\\?]*+)\z/
    private_constant :ONE_AREA, :LIMITS, :SHORT_FORMULA, :MAX_TAB_RATIO, :MAX_BREAKS, :MAX_PAGES, :MAX_LINKS, :MAX_ITEM, :MAX_SORT_CONDITIONS, :TOP_ITEMS, :DATE_PARTS,
                     :FILTER_NEEDS, :NOT_A_RANGE_NAME

    # The numbers of each kind of chart part with which Excel opens a file, under the names that
    # DslHelpers::CHART_PARTS has.
    log_base = (2..1000)
    from_zero = (0..)
    from_one = (1..)
    category = { log_base: log_base, label_offset: (0..1000), tick_label_skip: from_one, tick_mark_skip: from_one }.freeze
    units = { major_unit: from_zero, minor_unit: from_zero }.freeze
    marker = (2..72)
    CHART_RANGES = {
      chart: {
        gap_width: (0..500), gap_depth: (0..500), overlap: (-100..100), first_slice_angle: (0..360), hole_size: (0..90), bubble_scale: (0..300), style: (1..48)
      }.freeze,
      category_axis: category, axis_with_units: { **category, **units }.freeze, value_axis: { log_base: log_base, **units }.freeze,
      series_axis: category.slice(:tick_label_skip, :tick_mark_skip).freeze,
      marker: { size: marker }.freeze, pivot_marker: { size: marker }.freeze,
      trendline: { order: (2..6), period: (2..255) }.freeze,
      view_3d: { rotation_x: (-90..90), rotation_y: (0..360), height_percent: (5..500), depth_percent: (20..2000), perspective: (0..240) }.freeze
    }.freeze
    # The sizes of a font in points.
    FONT_SIZES = (1..4000)
    # The parts of a chart that name what they belong to by its index.
    INDEXED = %i[data_point data_label legend_entry band_format].freeze
    # Where a chart of a type has its data labels, for the types that Excel opens with a position.
    around = %i[bottom center left right top].freeze
    slices = %i[best_fit center in_end out_end].freeze
    LABEL_POSITIONS = {
      bar: %i[center in_base in_end out_end].freeze, line: around, scatter: around, bubble: around, stock: around, pie: slices, pie3d: slices, of_pie: slices
    }.freeze
    STACKED = %i[stacked percent_stacked].freeze
    SURFACES = %i[surface surface3d].freeze
    # The ways to show a data field of a pivot table that compare it with an item, and the numbers
    # that stand for the item before and after each one.
    SHOWN_BY_ITEM = %i[difference percent percent_difference].freeze
    NEAR_ITEMS = (1_048_828..1_048_829)
    private_constant :CHART_RANGES, :FONT_SIZES, :INDEXED, :LABEL_POSITIONS, :STACKED, :SURFACES, :SHOWN_BY_ITEM, :NEAR_ITEMS

    # What most formulas with a mistake have and few without: an operator without a value on one
    # of its sides, a "$" that no reference follows, a range of rows, or a word that starts with a digit.
    DOUBTFUL = %r{[0-9]:[$]?[0-9]|(?<![\p{L}\p{N}_.\\$])[0-9][0-9.]*+[\p{L}_]|[-+*/^&:]\s*+(?:[),*/^&=<>:]|\z)|[=<>]\s*+(?:[),*/^&:]|\z)|<>[=<>]|=[=<>]|>[<>]|(?:\A|[(,])\s*+[*/^&=<>:]|\$(?![A-Za-z0-9])}
    # A String, a quoted sheet name, the brackets of a structured reference, a comparison,
    # white space, a word, or one other character.
    TOKEN = /"(?:[^"]|"")*+"|'(?:[^']|'')*+'|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*+\])*+\]|<>|<=|>=|\s++|[\p{L}\p{N}_.\\?]++|./m
    WORD = /\A[\p{L}\p{N}_.\\?]/
    # The parts of a formula that can hold a text like the one of a cell.
    APART = /"(?:[^"]|"")*+"|'(?:[^']|'')*+'|\[[^\[\]]*\]/
    # Numbers with colons between them, which are a range of rows, and not a time.
    ROWS = /(?<![\p{L}\p{N}_.\\:$])[$]?[0-9]++(?::[$]?[0-9]++)++(?![\p{L}\p{N}_.\\])/
    # A word that starts with a digit and is no number. One before a "!" is the name of a sheet.
    NOT_A_NUMBER = /(?<![\p{L}\p{N}_.\\$])[0-9](?![0-9.]*+(?:E[0-9]*+)?(?![\p{L}\p{N}_.\\]))[\p{L}\p{N}_.\\]*+(?!!)/i
    # A reference to another workbook by its number among the links of a file, as in [1]Sheet1!A1.
    # A column of a table can be named 1 too, but no "!" ends the word after it.
    BOOK_NUMBER = %r{(?<![\p{L}\p{N}_.\\\]])\[[1-9][0-9]*\][^\s\[\]'"(),;{}+\-*/^&=<>!]*+!|'\[[1-9][0-9]*\](?:[^']|'')*+'!}
    # A cell that no sheet is named for.
    CELL_ALONE = /(?<![!:$\p{L}\p{N}_.\\])\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?![\p{L}\p{N}_.\\(!])/
    # A "#" that is left of a reference to a spilled range. The one of an error value starts a value.
    STRAY_HASH = /[\p{L}\p{N}_.)}']#/
    CLOSING = { "(" => ")", "{" => "}" }.freeze
    NOT_CLOSED = { '"' => "a text", "'" => "a sheet name", "[" => "a bracket" }.freeze
    PREFIX = %w[+ -].freeze
    BINARY = %w[* / ^ & = < > <= >= <> :].freeze
    # Most formulas that Excel reads: values with operators between them, where a value is a number, a text, a row
    # of constants, a cell, a range, a name, a part of a table, a call, or one of these in parentheses. {Scan} and
    # {Neighbors} read the other ones. The groups are atomic, so that the time grows with the length only.
    PLAIN = %r{
      \A=?+(?<sum>(?>\s*+[-+@]*+
        (?<value>(?>
          (?:[0-9]++(?:\.[0-9]*+)?+|\.[0-9]++)(?:E[-+]?[0-9]++)?+(?![\p{L}\p{N}_.\\?(!:]) |
          "[^"]*+"(?!["(]) |
          \{(?<item>-?+[0-9]++(?:\.[0-9]++)?+|"[^"]*+")(?:,\g<item>)*+\} |
          (?<place>(?>(?:'[^'\[]++'|[\p{L}_][\p{L}\p{N}_.]*+)!)?+
            (?>\$?[A-Z]{1,3}\$?[1-9][0-9]*+(?![\p{L}\p{N}_.\\?(!$]) |
              \$[A-Z]{1,3}:\$[A-Z]{1,3}(?![\p{L}\p{N}_.\\?(!$]) | [\p{L}_][\p{L}\p{N}_.]*+(?:\[(?:[^\[\]']*+|(?:\[[^\[\]']*+\]|[,:\ ])*+)\])?+(?![\\?!$\[]))
          )(?::\g<place>)*+(?:\((?:\g<sum>|\s*+)(?:,(?:\g<sum>|\s*+))*+\))?+ |
          \(\g<sum>\)
        )%?+)
        (?:\s*+(?:<>|<=|>=|[-+*/^&=<>])\s*+[-+@]*+\g<value>)*+\s*+
      ))\z
    }x
    private_constant :PLAIN
    # What a number format code shows as it is, and its conditions, colors, and locales.
    LITERAL = /General|\\.|[_*].|"[^"]*"|\[[^\[\]]*\]/mi
    NOT_A_CODE = /n/i
    # The exponent of a number, and the parts of a second.
    NOT_DATE = /E[+-]|[hms]\.0+/i
    DATE_LETTER = /[dmyhsgeb]/i
    private_constant :LITERAL, :NOT_A_CODE, :NOT_DATE, :DATE_LETTER
    private_constant :DOUBTFUL, :TOKEN, :WORD, :APART, :BOOK_NUMBER, :CELL_ALONE, :STRAY_HASH, :ROWS, :NOT_A_NUMBER, :CLOSING, :NOT_CLOSED, :PREFIX, :BINARY

    # The numbers of the functions of a totals row in the formula that Excel gives them.
    TOTALS_FUNCTIONS = { "average" => 101, "countNums" => 102, "count" => 103, "max" => 104, "min" => 105, "stdDev" => 107, "sum" => 109, "var" => 110 }.freeze
    private_constant :TOTALS_FUNCTIONS

    # A range of rows and a range of columns, as print titles take them.
    ROW_RUN = /\A[1-9]\d{0,6}:[1-9]\d{0,6}\z/
    COLUMN_RUN = /\A[A-Z]{1,3}:[A-Z]{1,3}\z/
    private_constant :ROW_RUN, :COLUMN_RUN

    # Where {problems} keeps what it collects, for each fiber.
    PROBLEMS = :xlsxrb_excel_problems
    private_constant :PROBLEMS

    class << self
      # Raises that Excel does not open a file with +what+ because of +problem+, unless that is nil.
      # In the block of {problems} it is told there instead.
      #: (String what, String? problem) -> void
      def refuse(what, problem)
        return unless problem

        found = Thread.current[PROBLEMS]
        return found << "#{what} #{problem}" if found

        raise ArgumentError, "#{what} #{problem}. Excel does not open a file with it"
      end

      # Returns what the checks that the block calls find, for a workbook that is asked whether it is valid.
      #: () { () -> void } -> Array[String]
      def problems
        held = Thread.current[PROBLEMS]
        found = [] #: Array[String]
        Thread.current[PROBLEMS] = found
        yield
        found
      ensure
        Thread.current[PROBLEMS] = held
      end

      # Checks what a sheet of a workbook holds besides its cells, as a builder checks what it is given.
      #: (Elements::Worksheet sheet) -> void
      def check_sheet(sheet)
        sheet.data_validations.each { |rule| check_data_validation([rule.to_h]) }
        sheet.conditional_formats.each { |rule| check_conditional_format([rule.to_h]) }
        sheet.sparkline_groups.each { |group| check_sparklines(group.to_h[:sparklines]) }
        sheet.hyperlinks.each { |link| check_length("The tooltip of the link on #{link.ref}", :tooltip, link.tooltip) }
        sheet.charts.each { |chart| check_chart(chart.to_h) }
        sheet.pivot_tables.each { |pivot| check_held_pivot_table(pivot) }
        check_sheet_comments(sheet)
        check_sheet_settings(sheet)
        check_sheet_tables(sheet)
        sheet.filter_columns.each { |index, filter| check_filter_column(index, filter.to_spec) }
        sort_state = sheet.sort_state.to_h
        conditions = sort_state[:conditions] || []
        check_sort_state(sort_state, sheet.auto_filter&.ref) if conditions.all? { |condition| condition[:ref].nil? || DslHelpers.parse_merge_bounds(condition[:ref]) }
      end

      # Checks the properties of a workbook. Its tab_ratio has a type that holds the numbers Excel takes.
      #: (Elements::WorkbookProperties? workbook, Elements::AppProperties? app, Hash[String, Elements::CustomProperty]? custom) -> void
      def check_properties(workbook, app, custom)
        check_length("The code_name of a workbook", :code_name, workbook&.code_name)
        check_app_version(app&.app_version)
        custom&.each_key { |name| check_custom_property(name) }
      end

      # Checks the names, the number formats, and the indexes of formats of a workbook.
      #: (Array[Elements::Worksheet] sheets, Array[Elements::DefinedName] defined_names, Elements::Styles? styles) -> void
      def check_book(sheets, defined_names, styles)
        defined_names.each do |defined|
          check_formulas("the defined name #{defined.name}", defined.value, :name)
          check_length("The comment of the defined name #{defined.name}", :name_comment, defined.comment)
        end
        styles&.fonts&.each { |font| check_font_name(font.name) }
        styles&.number_formats&.each_value { |code| refuse("The number format #{shown(code)}", number_format_problem(code)) }
        indexes = sheets.flat_map { |sheet| format_indexes(rules: sheet.conditional_formats, tables: sheet.tables, filters: sheet.filter_columns, sort_state: sheet.sort_state) }
        check_format_indexes(indexes, styles ? styles.differential_formats.size : 0)
      end

      #: (String what, Symbol kind, untyped text) -> void
      def check_length(what, kind, text)
        refuse(what, length_problem(kind, text)) unless text.nil?
      end

      #: (Elements::RichText text, String cell) -> void
      def check_rich_text(text, cell)
        check_length("The rich text of the cell #{cell}", :rich_text, text.to_s)
      end

      # Checks that a number of a cell is not larger than a Float, which Excel holds all numbers as.
      #: (Integer | Float | BigDecimal number) -> void
      def check_number(number)
        return if number.to_f.finite?

        refuse("The number #{number.to_s[0, 20]}... in a cell", "is larger than #{Float::MAX}")
      end

      # Takes back the shared formulas that were checked for a row that was not taken.
      #: (Hash[untyped, bool] shared, Integer known) -> void
      def forget_formulas(shared, known)
        shared.keys.drop(known).each { |index| shared.delete(index) }
      end

      # Checks a formula of a cell. +shared+ holds the indexes of the shared formulas that were
      # given with their range, which the cells after it name by index. +place+ is the 0-based row
      # and column of the cell.
      #: (Elements::Formula formula, Hash[untyped, bool] shared, [Integer, Integer]? place) -> void
      def check_formula(formula, shared, place)
        text = formula.expression
        plain = plain_formula?(text)
        problem = (plain ? long_problem(text) : formula_problem(text)) || (range_problem(formula, shared, place) if formula.type)
        refuse("The formula #{shown(text)}", problem) if problem
        warn_mistake("The formula #{shown(text)}", text) unless plain || problem
        result = formula.cached_value
        check_number(result) if result.is_a?(Integer) || result.is_a?(BigDecimal)
      end

      # Checks the formulas of a conditional format, a data validation, a sparkline, or a defined name.
      #: (String what, untyped formulas, ?Symbol place) -> void
      def check_formulas(what, formulas, place = :rule)
        Array(formulas).each do |formula|
          problem = formula_problem(formula, place)
          refuse("The formula #{shown(formula)} of #{what}", problem) if problem
          warn_mistake("The formula #{shown(formula)} of #{what}", formula, place) unless problem
        end
      end

      # Returns the indexes of formats that the parts of a sheet are given, each with what it is given to
      # and its keyword. The parts are Hashes, or the value objects of them.
      #: (rules: Array[untyped], tables: Array[untyped], filters: Hash[Integer, untyped], sort_state: untyped) -> Array[[String, untyped]]
      def format_indexes(rules:, tables:, filters:, sort_state:)
        given = rules.map(&:to_h).map { |rule| ["The conditional format on #{rule[:sqref]} has differential_format_id:", rule[:differential_format_id]] } #: Array[[String, untyped]]
        tables.map(&:to_h).each do |table|
          DslHelpers::TABLE_FORMAT_KEYS.each { |key| given << ["The table on #{table[:ref]} has #{key}:", table[key]] }
          table[:columns].grep_v(String).map(&:to_h).each do |column|
            what = "The column #{shown(column[:name].to_s)} of the table on #{table[:ref]} has"
            given.push(["#{what} data_differential_format_id:", column[:data_differential_format_id]], ["#{what} totals_row_differential_format_id:", column[:totals_row_differential_format_id]])
          end
        end
        filters.each { |index, filter| given << ["The filter of column #{index} has differential_format_id:", Elements::FilterColumn.spec_of(index, filter)[:differential_format_id]] }
        conditions = sort_state.to_h[:conditions] || []
        conditions.map(&:to_h).each { |condition| given << ["The sort condition on #{condition[:ref]} has differential_format_id:", condition[:differential_format_id]] }
        given.select { |_, index| index.is_a?(Integer) }
      end

      # Checks the indexes that {format_indexes} returned in a workbook that has +count+ formats.
      #: (Array[[String, untyped]] indexes, Integer count) -> void
      def check_format_indexes(indexes, count)
        formats = count.zero? ? "no such format" : "the formats 0..#{count - 1}"
        indexes.each { |what, index| refuse("#{what} #{index},", "and the workbook has #{formats}") if index >= count }
      end

      # Checks the largest style index that the cells, rows, and columns of a workbook with +count+ cell
      # formats are given. A workbook always has the default one.
      #: (Integer index, Integer count) -> void
      def check_style_index(index, count)
        last = [count - 1, 0].max
        refuse("The style index #{index}", "is not in the styles of the workbook, 0..#{last}") if index > last
      end

      # Checks the rules that a data validation gives, which differ only in their ranges.
      #: (Array[Hash[Symbol, untyped]] rules) -> void
      def check_data_validation(rules)
        rule = rules.first or return
        check_formulas("a data validation", rule.values_at(:formula1, :formula2))
        %i[prompt prompt_title error error_title].each { |key| check_length("The #{key} of a data validation", key, unescaped(rule[key])) }
      end

      #: (Array[Hash[Symbol, untyped]] rules) -> void
      def check_conditional_format(rules)
        rule = rules.first or return
        refuse("The conditional format on #{rule[:sqref]}", "has no type:") if rule[:type].nil?
        refuse("The conditional format on #{rule[:sqref]}", "is of type :cell_is and has no operator:") if rule[:type] == :cell_is && rule[:operator].nil?
        thresholds = rule.values_at(:color_scale, :data_bar, :icon_set).grep(Hash).flat_map { |part| part[:thresholds] || [] }
        refuse("The conditional format on #{rule[:sqref]}", "has an entry of thresholds: without type:") if thresholds.any? { |threshold| threshold[:type].nil? }
        check_formulas("a conditional format", rule[:formulas])
      end

      #: (untyped sparklines) -> void
      def check_sparklines(sparklines)
        refuse("A sparkline_group", "has no sparklines") if [*sparklines].empty?
        Array(sparklines).each do |sparkline|
          cell, formula = sparkline.to_h.values_at(:sqref, :formula)
          refuse("The sparkline on #{cell.inspect}", "is not on a cell") unless cell.nil? || collecting? || cell.split.all? { |ref| DslHelpers.canonical_range(ref) }
          check_formulas("a sparkline", formula, :name)
          refuse("The sparkline on #{cell}", "has the formula #{formula.inspect}, which is not the cells of one row or one column, such as \"Sheet1!A1:E1\"") unless data_line?(formula.to_s) || formula_problem(formula, :name)
        end
      end

      # Whether +formula+ is one row or one column of cells, or a name, which may stand for one.
      #: (String formula) -> bool
      def data_line?(formula)
        area = formula.strip.delete_prefix("=")[ONE_AREA, :area]
        first, last = (area || formula).upcase.delete("$").split(":", 2)
        return formula.empty? || formula == "#REF!" if area.nil?
        # A name, or a cell without its sheet, which {check_formulas} refuses.
        return !%w[TRUE FALSE].include?(first) if last.nil?

        rows, columns = [first, last].map { |ref| [ref[/\d+\z/].to_i, ref[/\A[A-Z]+/].to_s] }.transpose
        inside = rows.max <= MAX_ROW && columns.all? { |column| column.empty? || Elements::Cell._column_index(column) < MAX_COLUMN }
        inside && ((rows == [rows.min] * 2 && rows.min.positive?) || (columns.uniq.one? && columns != ["", ""]))
      end

      #: (Hash[Symbol, untyped] header_footer) -> void
      def check_header_footer(header_footer)
        header_footer.each { |key, text| check_length("The #{key} of a sheet", :header_footer, text) if text.is_a?(String) }
      end

      # Checks the text of a comment, and that its cell has no other one and no thread. +cells+ holds
      # what each cell has: the author of its comment, and +true+ for a thread.
      #: (Elements::Comment comment, Hash[String, Array[untyped]] cells) -> void
      def check_comment(comment, cells)
        cell = comment.ref.to_s
        held = (cells[cell] ||= [])
        check_length("The comment on #{cell}", :comment, comment.text)
        refuse("A second comment on #{cell}", "is not possible") if (held - [true]).any?
        check_thread_shown(cell, "a comment") if held.include?(true) && !thread_author?(comment.author)
        held << comment.author.to_s
      end

      # Checks the text and the ids of a threaded comment. +threads+ holds, by its id, whether each comment before
      # it starts a thread, which a reply needs. +cells+ is that of {check_comment}.
      #: (Hash[Symbol, untyped] comment, Hash[String, bool] threads, Hash[String, Array[untyped]] cells) -> void
      def check_threaded_comment(comment, threads, cells)
        what = "The threaded comment on #{comment[:ref]}"
        check_length(what, :comment, comment[:text])
        id, parent_id = comment.values_at(:id, :parent_id)
        refuse(what, "has the id #{id}, which is no GUID") unless id.match?(DslHelpers::GUID)
        refuse(what, "has the id of another comment, #{id}") if threads.key?(id)
        refuse(what, "answers #{parent_id}, which is no comment before it that starts a thread") if parent_id&.match?(DslHelpers::GUID) && !threads[parent_id]
        held = (cells[comment[:ref]] ||= [])
        other = held.include?(true) ? "another thread" : "a comment"
        check_thread_shown(comment[:ref], other) unless parent_id || held.all? { |author| thread_author?(author) }
        threads[id] = parent_id.nil?
        held << true unless parent_id
      end

      # Whether +author+ is the one of a comment that stands for a thread, by which Excel finds the thread.
      #: (untyped author) -> bool
      def thread_author?(author)
        author.to_s.start_with?("tc=")
      end

      # Excel opens such a file, so {problems} does not tell of it.
      #: (String cell, String other) -> void
      def check_thread_shown(cell, other)
        raise ArgumentError, "The threaded comment on #{cell} is not shown by Excel, as the cell has #{other}" unless collecting?
      end

      #: (untyped ratio) -> void
      def check_tab_ratio(ratio)
        refuse("The tab_ratio #{ratio}", "is more than #{MAX_TAB_RATIO}") if ratio.is_a?(Integer) && ratio > MAX_TAB_RATIO
      end

      #: (Hash[Symbol, untyped] pane) -> void
      def check_freeze_pane(pane)
        refuse("A freeze_pane of #{pane[:row]} rows", "leaves no row of the sheet") if pane[:row] >= MAX_ROW
        refuse("A freeze_pane of #{pane[:column]} columns", "leaves no column of the sheet") if pane[:column] >= MAX_COLUMN
      end

      # Excel does not open a file with a selection of a pane that the sheet does not have.
      #: (untyped selections, untyped freeze_pane, untyped split_pane) -> void
      def check_selections(selections, freeze_pane, split_pane)
        panes = DslHelpers.panes_of(freeze_pane, split_pane)
        [selections].flatten.compact.each do |selection|
          pane = Elements::Enums.to_xml(:pane, selection.to_h[:pane])
          refuse("The selection of the pane #{pane}", "is in none of the panes of the sheet") unless pane.nil? || panes.include?(pane)
        end
      end

      #: (String name) -> void
      def check_sheet_name(name)
        refuse("The sheet name \"\"", "is empty") if name.empty?
      end

      # Checks that the print titles of a sheet are ranges of its rows and columns.
      #: (String? rows, String? columns) -> void
      def check_print_titles(rows, columns)
        outside = [] #: Array[String]
        outside << "print_titles rows: #{shown(rows)} is no range of rows of a sheet, such as \"1:2\"" unless rows.nil? || (rows.match?(ROW_RUN) && rows.split(":").all? { |row| row.to_i <= MAX_ROW })
        outside << "print_titles columns: #{shown(columns)} is no range of columns of a sheet, such as \"A:B\"" unless columns.nil? || (columns.match?(COLUMN_RUN) && columns.split(":").all? { |column| Elements::Cell._column_index(column) < MAX_COLUMN })
        raise ArgumentError, outside[0] if outside.any? && !collecting?

        outside.each { |problem| refuse("The", problem) }
      end

      # Checks the number of copies and pages of a page setup.
      #: (Hash[Symbol, untyped] page_setup) -> void
      def check_page_setup(page_setup)
        page_setup.slice(:copies, :fit_to_width, :fit_to_height).each do |key, number|
          refuse("#{key}: #{number} of a page setup", "is more than #{MAX_PAGES}") if number.is_a?(Integer) && number > MAX_PAGES
        end
      end

      # Checks that a sheet has the columns that are given a width, a style, or a group.
      #: (Array[Integer] indexes) -> void
      def check_columns(indexes)
        outside = indexes.find { |index| index >= MAX_COLUMN }
        refuse("The column #{outside}", "is outside a sheet, whose last one is #{MAX_COLUMN - 1}, counted from 0") if outside
      end

      # Checks the number of page breaks that a sheet is to have, and reports the first over the limit.
      #: (String kind, Integer count) -> void
      def check_breaks(kind, count)
        refuse("A sheet with #{count} #{kind} breaks", "has more than #{MAX_BREAKS}") if count == MAX_BREAKS + 1
      end

      #: (Integer count) -> void
      def check_links(count)
        refuse("A sheet with #{count} hyperlinks", "has more than #{MAX_LINKS}") if count == MAX_LINKS + 1
      end

      #: (untyped version) -> void
      def check_app_version(version)
        refuse("The app_version #{shown(version)}", "is no version such as \"16.0300\"") if version.is_a?(String) && !version.match?(/\A\d+\.\d/)
      end

      # Checks the name of a protected range, which no other of its sheet has. +names+ holds the ones given
      # before in the form in which names are the same whatever their case is.
      #: (String name, Set[String] names) -> void
      def check_protected_range(name, names)
        what = "The protected range #{shown(name)}"
        text = Ooxml::Utils.utf8_text(name)
        return refuse(what, "has an empty name") if text.empty?

        refuse(what, "has a name with #{text[NOT_A_RANGE_NAME].inspect}") if text.match?(NOT_A_RANGE_NAME)
        check_length(what, :protected_range, text)
        refuse(what, "has the name of another one") unless names.add?(text.downcase(:fold))
      end

      # Checks the numbers of a chart, what its parts belong to, and what its type has no place for.
      # A value of another type than the one of its keyword is left to {DslHelpers.chart_members}.
      #: (Hash[Symbol, untyped] chart) -> void
      def check_chart(chart)
        points = DslHelpers.chart_of_points?(chart)
        DslHelpers.each_chart_part(:chart, chart, "chart") do |kind, part, context|
          units = kind.equal?(:category_axis) && (points || part[:type].equal?(:date))
          check_chart_numbers(kind, units ? :axis_with_units : kind, part, context)
          check_chart_font(part, context)
          refuse(context, "has an entry without index:") if INDEXED.include?(kind) && part[:index].nil?
          check_log_axis(part, context) if part[:log_base]
          refuse(context, "has built_in_unit: and custom_unit:, which are two units") if kind.equal?(:display_units) && part[:built_in_unit] && part[:custom_unit]
        end
        check_chart_series(chart)
      end

      # Checks what a chart gives that depends on the type of its series, and the order of them.
      #: (Hash[Symbol, untyped] chart) -> void
      def check_chart_series(chart)
        series = chart[:series] || []
        types = series.map { |item| DslHelpers.chart_series_type(item, chart[:type]) }
        order, = series.each_with_index.map { |item, index| item[:order] || index }.tally.find { |_, count| count > 1 }
        refuse("The order #{order} of a chart series", "is the one of another series, where a series without order: has its index") if order
        flat = types.empty? ? DslHelpers.chart_series_type({}, chart[:type]) : (types - SURFACES).first
        refuse("band_formats: of a chart", "is given for a series of type #{flat.inspect}") if chart[:band_formats] && flat && !SURFACES.include?(flat)
        series.zip(types) { |item, type| check_label_positions(item.fetch(:data_labels, chart[:data_labels]), type, item[:grouping] || chart[:grouping]) }
      end

      # Checks which fields a pivot table names and how often, the names of its data fields, its
      # items, and where its data begins.
      #: (Hash[Symbol, untyped] pivot) -> void
      def check_pivot_table(pivot)
        check_pivot_fields(pivot)
        names = pivot.fetch(:data_fields).map { |field| field.fetch(:name) }
        name = names.find { |given| names.count(given) > 1 }
        refuse("The data field #{shown(name)} of a pivot table", "has the name of another one") if name
        check_pivot_field_names(pivot.fetch(:field_names)) if pivot.fetch(:field_names)
        pivot_values(pivot).each { |field, items| check_pivot_items(field, items) }
        pivot.fetch(:data_fields).each { |field| check_pivot_base(field, pivot) }
        check_pivot_pages(pivot)
        header, data = pivot.values_at(:first_header_row, :first_data_row).map { |row| row || 1 }
        refuse("first_header_row: #{header} of a pivot table", "is after first_data_row: #{data}") if header > data
      end

      # Checks a pivot table of a workbook. One that is not written for another reason is told of with that.
      #: (Elements::PivotTable pivot) -> void
      def check_held_pivot_table(pivot)
        held = pivot.to_h
        DslHelpers.check_pivot_part_values(:pivot_table, held, "pivot_table")
        names = pivot.field_names
        data = pivot.data_fields.map { |field| DslHelpers.resolve_pivot_data_field(field, names) }
        data.each { |field| DslHelpers.check_pivot_part_values(:data_fields, field, "pivot_table data_fields") }
        check_pivot_table({ **held, data_fields: data, source_ref: pivot.source_ref, field_names: names })
      rescue ArgumentError => e
        Thread.current.fetch(PROBLEMS) << e.message
      end

      # Returns the values that a pivot table gives for its fields: in items:, or in its cache for a field that lists them.
      #: (Hash[Symbol, untyped] pivot) -> Hash[Integer, Array[untyped]?]
      def pivot_values(pivot)
        listed = (pivot.dig(:cache, :fields) || []).each_with_index.filter_map do |field, index|
          [index, field[:shared_items]] if pivot.dig(:fields, index, :items)
        end
        { **listed.to_h, **pivot[:items] }
      end

      # Checks which item a page field shows, and that there is room for the page fields above the pivot table.
      #: (Hash[Symbol, untyped] pivot) -> void
      def check_pivot_pages(pivot)
        pages = pivot[:page_fields] || []
        pages.each do |field|
          item, index = field.values_at(:item, :field)
          count = pivot_item_count(pivot, index)
          refuse("The page field #{index} of a pivot table", "has item: #{item}, but the field has #{count.to_i} items") if item && item >= count.to_i
        end
        row, = DslHelpers.parse_merge_bounds(pivot[:destination])
        return unless row && pages.any?

        rows, = Elements::PivotParts.page_counts(Elements::PivotTable.new(**pivot))
        refuse("The pivot table at #{pivot.fetch(:destination)}", "has #{rows} rows of page fields, which take the rows above it with an empty one between") if row <= rows
      end

      # Checks what a data field that is shown in relation to an item of another field names.
      #: (Hash[Symbol, untyped] field, Hash[Symbol, untyped] pivot) -> void
      def check_pivot_base(field, pivot)
        shown, base, item = field.values_at(:show_data_as, :base_field, :base_item)
        return unless shown == :run_total || SHOWN_BY_ITEM.include?(shown)

        what = "show_data_as: #{shown.inspect} of a pivot table data field"
        return refuse(what, "has no base_field:") if base.nil?

        fields = pivot[:field_names]&.size
        return refuse(what, "has base_field: #{base}, but the pivot table has #{fields} fields") if fields && base >= fields
        return if shown == :run_total || item.nil? || NEAR_ITEMS.cover?(item)

        count = pivot_item_count(pivot, base) or return
        refuse(what, "has base_item: #{item}, but items: gives #{count} items for the field #{base}; 1048828 is the previous item, and 1048829 the next one") unless item < count
      end

      # Returns how many values a pivot table has for the field +index+: as many as items: gives, or as its fields
      # list before their totals, where nil stands for a field without any.
      #: (Hash[Symbol, untyped] pivot, Integer index) -> Integer?
      def pivot_item_count(pivot, index)
        return [*pivot.dig(:items, index)].size if pivot[:items]&.key?(index) || pivot[:fields].to_a.empty?

        pivot.dig(:fields, index, :items)&.count { |item| [nil, :data].include?(item[:type]) }
      end

      # Rejects a pivot table whose fields have no names, or others than +header+, the ones its source
      # gives them, or nil if it is not known. Excel opens the file and shows such fields empty.
      #: (Hash[Symbol, untyped] pivot, Array[String]? header) -> void
      def check_pivot_names(pivot, header)
        names = pivot[:field_names]
        what = "The pivot table of #{pivot[:source_ref]}"
        raise ArgumentError, "#{what} has no field_names:, and not every header cell of its source is known and has a text, so Excel shows it empty" unless names

        name, wanted = names.zip(header || names).find { |given, text| !text.nil? && !given.to_s.casecmp?(text) }
        raise ArgumentError, "#{what} has the field name #{shown(name)}, but its source gives #{shown(wanted)}, so Excel shows the field empty" if wanted
      end

      #: (StyleBuilder style) -> void
      def check_style(style)
        code = style.number_format
        refuse("The number format #{shown(code)}", number_format_problem(code)) if code.is_a?(String)
        check_font_name(style.font_name)
      end

      #: (untyped name) -> void
      def check_font_name(name)
        return if name.nil?

        what = "The font name #{shown(name.to_s)}"
        return refuse(what, "is empty") if name.to_s.empty?

        check_length(what, :font_name, name)
      end

      # Checks the font that a workbook is created with: its name, its options, or an object of another kind.
      #: (untyped font) -> void
      def check_default_font(font)
        check_font_name(font.is_a?(Hash) ? font[:name] : font)
      end

      #: (String name) -> void
      def check_custom_property(name)
        refuse("A custom property", "has an empty name") if name.empty?
      end

      # Checks that a table has one row for its header and one for its totals at most, and a row
      # besides them, and that the filter of its
      # sheet, which a sheet has next to the ones of its tables, is apart from it.
      #: (Hash[Symbol, untyped] table, String? auto_filter) -> void
      def check_table(table, auto_filter)
        bounds = DslHelpers.parse_merge_bounds(table[:ref]) or return
        { header_row_count: header_rows(table), totals_row_count: table[:totals_row_count].to_i }.each do |key, count|
          refuse("The table on #{table[:ref]}", "has #{key}: #{count}, more than 1") if count > 1
        end
        refuse("The table on #{table[:ref]}", "has no row for data") if bounds[2] - bounds[0] < header_rows(table) + table[:totals_row_count].to_i
        check_filter(table, auto_filter)
        check_length("The comment of the table on #{table[:ref]}", :table_comment, table[:comment])
        table[:filter_columns].to_h.each { |index, filter| check_filter_column(index, Elements::FilterColumn.spec_of(index, filter)) }
        check_table_sort(table)
        table[:columns].each { |column| check_table_column("The column #{shown((column.is_a?(Hash) ? column[:name] : column).to_s)} of the table on #{table[:ref]}", column) }
      end

      #: (Hash[Symbol, untyped] table) -> void
      def check_table_sort(table)
        state = table[:sort_state].to_h
        return refuse("The table on #{table[:ref]}", "has a sort_state with column_sort:, and a table sorts its rows") if state[:column_sort]

        check_sort_state(state, nil) if (state[:conditions] || []).all? { |condition| DslHelpers.parse_merge_bounds(condition[:ref]) }
      end

      #: (String what, String | Hash[Symbol, untyped] column) -> void
      def check_table_column(what, column)
        column = { name: column } unless column.is_a?(Hash)
        check_length(what, :table_column, column[:name])
        check_length("The unique_name of #{what.sub("The", "the")}", :table_column, column[:unique_name])
        check_length("The totals_row_label of #{what.sub("The", "the")}", :table_label, column[:totals_row_label])
        header = %i[header_row_differential_format_id header_row_cell_style].find { |key| column[key] }
        refuse(what, "has #{header}:, a format of its header cell; format the cell itself") if header
        formulas = column.values_at(:calculated_column_formula, :totals_row_formula).compact
        refuse(what, "has an empty formula") if formulas.include?("")
        check_formulas(what.sub("The", "the"), formulas, :cell)
      end

      #: (Hash[Symbol, untyped] table, String? auto_filter) -> void
      def check_filter(table, auto_filter)
        filter = auto_filter && DslHelpers.parse_merge_bounds(auto_filter)
        bounds = DslHelpers.parse_merge_bounds(table[:ref]) if filter
        refuse("The auto_filter on #{auto_filter}", "is on the table on #{table[:ref]}, which has its own filter") if bounds && DslHelpers.ranges_overlap?(filter, bounds)
      end

      #: (Integer | String index, Hash[Symbol, untyped] filter) -> void
      def check_filter_column(index, filter)
        what = "The filter of column #{index}"
        need = FILTER_NEEDS[filter[:type]]
        refuse(what, "is of type #{filter[:type].inspect} and has no #{need}:") if need && filter[need].to_s.empty?
        refuse(what, "is of type :top10 and has value: #{filter[:value]}, which is not in #{TOP_ITEMS}") if filter[:type] == :top10 && filter[:value].is_a?(Numeric) && !TOP_ITEMS.cover?(filter[:value])
        refuse(what, icon_problem(filter[:icon_set], filter[:icon_id])) if filter[:type] == :icon_filter
        Array(filter[:date_group_items]).each { |item| check_date_group(what, item) }
      end

      # Checks a sort state against what a sheet can be sorted by: each condition is one column of the
      # range, or one row if columns are sorted, which a sheet with an auto_filter does not do.
      #: (Hash[Symbol, untyped]? sort_state, String? auto_filter) -> void
      def check_sort_state(sort_state, auto_filter)
        range = sort_state && DslHelpers.parse_merge_bounds(sort_state[:ref]) or return

        what = "The sort_state on #{sort_state[:ref]}"
        columns = sort_state[:column_sort] == true
        refuse(what, "has column_sort: on a sheet with an auto_filter, which sorts rows") if columns && auto_filter
        conditions = sort_state[:conditions] || []
        refuse(what, "has #{conditions.size} conditions, more than #{MAX_SORT_CONDITIONS}") if conditions.size > MAX_SORT_CONDITIONS
        refs = conditions.map { |condition| condition[:ref] }
        refuse(what, "has two conditions for #{refs.find { |ref| refs.count(ref) > 1 }}") if refs.uniq.size < refs.size
        refuse(what, "has a condition without ref:") if refs.include?(nil)
        conditions.each do |condition|
          refuse("#{what} with the condition on #{condition[:ref]}", sort_condition_problem(condition, range, columns))
        end
      end

      # Checks that the header cells of a table hold the names of its columns. The block returns the
      # values of the row with an index, [] for one that was not written, and nil for one it does
      # not know.
      #: (Hash[Symbol, untyped] table) { (Integer) -> untyped } -> void
      def check_table_header(table)
        bounds = DslHelpers.parse_merge_bounds(table[:ref])
        return if bounds.nil? || header_rows(table).zero?

        row, left = bounds
        values = yield(row) or return
        table[:columns].each_with_index do |column, index|
          name = (column.is_a?(Hash) ? column[:name] : column).to_s
          value = values[left + index]
          next if header?(name, value)

          cell = "#{Elements::Cell._column_letter(left + index)}#{row + 1}"
          held = value.nil? ? "is empty" : "holds #{shown_value(value)}"
          return refuse("The table on #{table[:ref]}", "has a column #{name.inspect}, but its header cell #{cell} #{held}")
        end
      end

      # Checks that the totals cells of a table hold what its columns give for them. The block is the
      # one of {check_table_header}, and the first problem is the one told. Excel shows a label and
      # the total of a function only when the cell holds them.
      #: (Hash[Symbol, untyped] table) { (Integer) -> untyped } -> void
      def check_table_totals(table)
        bounds = DslHelpers.parse_merge_bounds(table[:ref])
        return unless bounds && table[:totals_row_count].to_i == 1

        first, left, row, = bounds
        values = yield(row) or return
        table[:columns].each_with_index do |column, index|
          letter = Elements::Cell._column_letter(left + index)
          column = { name: column } unless column.is_a?(Hash)
          value = values[left + index]
          wanted = totals_cell_problem(column, value, "#{letter}#{first + header_rows(table) + 1}:#{letter}#{row}") or next
          what = "The table on #{table[:ref]}"
          problem = "has #{wanted}, but the totals cell #{letter}#{row + 1} #{value.nil? ? "is empty" : "holds #{shown_value(value)}"}"
          return refuse(what, problem) if !value.nil? || column[:totals_row_formula]

          raise ArgumentError, "#{what} #{problem}, and Excel shows no total" unless collecting?

          break
        end
      end

      # The indexes of the rows of a table whose cells are checked: its header row and its totals row.
      #: (Hash[Symbol, untyped] table) -> Array[Integer]
      def checked_rows(table)
        first, _, last = DslHelpers.parse_merge_bounds(table[:ref])
        [(first unless header_rows(table).zero?), (last if table[:totals_row_count].to_i.positive?)].compact
      end

      # Whether {problems} collects what the checks find. The workbook validation tells of references that
      # are no cells by itself.
      #: () -> bool
      def collecting?
        !Thread.current[PROBLEMS].nil?
      end

      #: (Elements::Worksheet sheet) -> void
      def check_sheet_comments(sheet)
        commented = {} #: Hash[String, Array[untyped]]
        sheet.comments.each { |comment| check_comment(comment, commented) }
        threads = {} #: Hash[String, bool]
        sheet.threaded_comments.each { |comment| check_threaded_comment(comment.to_h.merge(id: comment.id.to_s), threads, commented) if comment.id }
      end

      #: (Elements::Worksheet sheet) -> void
      def check_sheet_settings(sheet)
        check_header_footer(sheet.header_footer.to_h)
        check_page_setup(sheet.page_setup.to_h)
        check_print_titles(sheet.print_titles&.rows, sheet.print_titles&.columns)
        check_freeze_pane({ row: 0, column: 0, **sheet.freeze_pane.to_h.select { |_, count| count.is_a?(Integer) } })
        check_selections(sheet.selections, sheet.freeze_pane, sheet.split_pane)
        check_length("The code_name of a sheet", :code_name, sheet.sheet_properties&.code_name)
        sync_ref = sheet.sheet_properties&.sync_ref.to_s
        refuse("The sync_ref #{shown(sync_ref)}", "is no cell or range of a sheet") unless sync_ref.empty? || DslHelpers.canonical_range(sync_ref)
        { "row" => sheet.row_breaks, "column" => sheet.column_breaks }.each { |kind, breaks| check_breaks(kind, [breaks.size, MAX_BREAKS + 1].min) }
        check_links([sheet.hyperlinks.size, MAX_LINKS + 1].min)
        names = Set.new #: Set[String]
        sheet.protected_ranges.each { |range| check_protected_range(range.name.to_s, names) }
      end

      #: (Elements::Worksheet sheet) -> void
      def check_sheet_tables(sheet)
        return if sheet.tables.empty?

        rows = Array(sheet.rows).grep(Elements::Row).to_h { |row| [row.index, row] }
        sheet.tables.each do |held|
          table = held.to_h
          check_table(table, sheet.auto_filter&.ref)
          values = lambda do |index|
            cells = rows[index]&.cells || []
            cells.to_h { |cell| [cell.column_index, cell.formula || cell.value] }
          end
          check_table_header(table, &values)
          check_table_totals(table, &values)
        end
      end

      # Returns what is wrong with the length of +text+, or nil.
      #: (Symbol kind, untyped text) -> String?
      def length_problem(kind, text)
        text = text.to_s
        limit = LIMITS.fetch(kind)
        return if text.bytesize <= limit

        length = Ooxml::Utils.utf16_length(Ooxml::Utils.utf8_text(text))
        "has #{length} characters, more than #{limit}" if length > limit
      end

      # Returns what is wrong with a formula, or nil. +place+ is :cell, :rule for a conditional
      # format or a data validation, or :name for a defined name.
      #: (untyped text, ?Symbol place) -> String?
      def formula_problem(text, place = :cell)
        return unless text.is_a?(String)

        text = Ooxml::Utils.utf8_text(text)
        return book_problem(text) if place == :cell && !doubtful?(text)

        text = text.delete_prefix("=")
        return "is empty" if place == :name && text.strip.empty?

        written = Ooxml::FormulaNames.to_file(text)
        length_problem(:formula, written) || Scan.new(text, place).problem || book_problem(text) || number_problem(text) ||
          ("has a \"#\" that follows neither a cell nor a name" if written.gsub(APART, "'").match?(STRAY_HASH)) ||
          ("names a cell without its sheet" if place == :name && text.gsub(APART, "'").match?(CELL_ALONE))
      end

      # Returns what is wrong with a number format code, or nil.
      #: (untyped code) -> String?
      def number_format_problem(code)
        return unless code.is_a?(String)

        # What is left are the characters with a meaning, and the ones that nothing closes.
        rest = Ooxml::Utils.utf8_text(code).gsub(LITERAL, "")
        return "has a #{rest[NOT_A_CODE].inspect} that is not in quotes" if rest.match?(NOT_A_CODE)
        return "has a quotation mark that is not closed" if rest.include?('"')
        return "has a bracket that is not closed" if rest.include?("[")
        return "ends with #{rest[-1].inspect}, which nothing follows" if rest.match?(/[\\_*]\z/)

        rest.split(";").each do |section|
          letters = section.gsub(NOT_DATE, "")
          return "has #{letters[DATE_LETTER].inspect} next to digits and not in quotes" if letters.match?(DATE_LETTER) && letters.match?(/[0#?]/)
        end
        sections = rest.count(";") + 1
        "has #{sections} sections, more than 4" if sections > 4
      end

      private

      #: (Hash[Symbol, untyped] pivot) -> void
      def check_pivot_fields(pivot)
        data = pivot.fetch(:data_fields).map { |field| field.fetch(:field) }
        pages = (pivot[:page_fields] || []).map { |field| field.fetch(:field) }
        axes = pivot.fetch(:row_fields) + pivot.fetch(:column_fields) + pages
        count = DslHelpers.pivot_field_count(pivot.fetch(:source_ref), pivot.fetch(:field_names), axes + data)
        unknown = (axes - [DslHelpers::PIVOT_VALUES_FIELD] + data).grep_v(0...count).first
        refuse("The field #{unknown} of a pivot table", "is none of its source, which has #{count}, counted from 0") if unknown
        twice = axes.find { |field| axes.count(field) > 1 }
        refuse("The field #{twice} of a pivot table", "is given twice in #{"page_fields:, " if pages.include?(twice)}row_fields: and column_fields:") if twice
      end

      # Excel does not open a file with a field that has no name, or the name of another one. Names
      # that differ only in case are different.
      #: (Array[untyped] names) -> void
      def check_pivot_field_names(names)
        names = names.map(&:to_s)
        empty = names.index("")
        refuse("The field #{empty} of a pivot table", "has an empty name in field_names:") if empty
        twice = names.tally.key(names.tally.values.find { |count| count > 1 })
        refuse("The field name #{shown(twice)} of a pivot table", "is given twice in field_names:") if twice
      end

      # Excel compares the texts of the items without regard to case.
      #: (Integer field, Array[untyped]? items) -> void
      def check_pivot_items(field, items)
        what = "The items of the field #{field} of a pivot table"
        keys = [*items].map do |item|
          item.is_a?(String) ? Ooxml::Utils.utf8_text(item).downcase : item
        end
        twice = keys.index { |key| keys.count(key) > 1 }
        refuse(what, "have #{items.fetch(twice).inspect} twice") if twice
        length = keys.grep(String) { |text| Ooxml::Utils.utf16_length(text) }.max.to_i
        refuse(what, "have a text of #{length} characters, more than #{MAX_ITEM}") if length > MAX_ITEM
      end

      #: (Symbol kind, Symbol limits, Hash[Symbol, untyped] part, String context) -> void
      def check_chart_numbers(kind, limits, part, context)
        CHART_RANGES.fetch(limits, {}).each do |key, range|
          number = part[key]
          next if number.nil? || range.cover?(number) || DslHelpers.chart_keyword_form(kind, key, number)

          refuse("#{context} #{key}: #{number}", range.end ? "is not in #{range}" : "is less than #{range.begin}")
        end
      end

      #: (Hash[Symbol, untyped] part, String context) -> void
      def check_chart_font(part, context)
        font = part[:font]
        size = font[:size] if font.is_a?(Hash)
        refuse("#{context} font size: #{size}", "is not in #{FONT_SIZES}") if size.is_a?(Numeric) && !FONT_SIZES.cover?(size)
      end

      #: (String what, Hash[Symbol, untyped] item) -> void
      def check_date_group(what, item)
        %i[date_time_grouping year].each { |key| refuse(what, "has a date group without #{key}:") if item[key].to_s.empty? }
        DATE_PARTS.each do |key, range|
          number = item[key]
          refuse(what, "has a date group with #{key}: #{number}, which is not in #{range}") if number.is_a?(Integer) && !range.cover?(number)
        end
      end

      # Returns the problem with the index of an icon in its set, or nil. The name of a set starts
      # with the number of its icons, and the set of a sort condition without one has three.
      #: (untyped icon_set, untyped icon_id) -> String?
      def icon_problem(icon_set, icon_id)
        icons = (Elements::Enums.to_xml(:cf_icon_set, icon_set) || "3").to_i
        "has icon_id: #{icon_id}, but its icons are 0 to #{icons - 1}" if icon_id.is_a?(Integer) && icons.positive? && icon_id >= icons
      end

      #: (Hash[Symbol, untyped] condition, [Integer, Integer, Integer, Integer] range, untyped columns) -> String?
      def sort_condition_problem(condition, range, columns)
        bounds = DslHelpers.parse_merge_bounds(condition[:ref]) or return
        top, left, bottom, right = bounds
        return "is not in one #{columns ? "row" : "column"}" if columns ? top != bottom : left != right
        return "is outside of the range" unless DslHelpers.ranges_overlap?(bounds, range)

        icon_problem(condition[:icon_set], condition[:icon_id])
      end

      #: (Hash[Symbol, untyped] axis, String context) -> void
      def check_log_axis(axis, context)
        %i[min max].each do |key|
          limit = axis[key]
          refuse("#{context} #{key}: #{limit}", "is not more than 0, which an axis with log_base: needs") if limit.is_a?(Numeric) && !limit.positive?
        end
      end

      #: (Hash[Symbol, untyped]? labels, Symbol type, Symbol? grouping) -> void
      def check_label_positions(labels, type, grouping)
        return unless labels

        places = LABEL_POSITIONS.fetch(type, [])
        places -= %i[out_end] if STACKED.include?(grouping)
        [labels, *labels[:labels]].each do |label|
          position = label[:position]
          next if position.nil? || places.include?(position)

          refuse("The position #{position.inspect} of a data label", "is none of a chart of type #{type.inspect}, which has #{places.empty? ? "none" : places.map(&:inspect).join(", ")}")
        end
      end

      # Returns what is wrong with a text like "9:00" or "10kg" in a formula, or nil.
      #: (String text) -> String?
      def number_problem(text)
        plain = text.gsub(APART, "'")
        rows = plain.scan(ROWS).find do |range|
          ends = range.delete("$").split(":").map(&:to_i)
          ends.size > 2 || ends.any? { |row| !row.between?(1, 1_048_576) }
        end
        return "has #{rows}, which is no range of rows; a time is written as TIME(9,0,0)" if rows

        word = plain[NOT_A_NUMBER]
        "has #{word}, which is neither a number nor a name" if word
      end

      # The links that the numbers stand for are in the file a formula was read from, and not in a new one.
      #: (String text) -> String?
      def book_problem(text)
        return unless text.include?("[") && text.gsub(/"[^"]*+"/, "").match?(BOOK_NUMBER)

        "names another workbook by a number, for which the file has no link; name it as in [Book1.xlsx]Sheet1!A1"
      end

      #: (Hash[Symbol, untyped] table) -> Integer
      def header_rows(table)
        table[:header_row_count]&.to_i || 1
      end

      # Returns what a column gives for its totals cell when +value+ is not that, or nil. Excel takes
      # any formula for a column with a formula, a value or the formula of the function for one with a
      # function, and only a text or nothing for one with neither.
      #: (Hash[Symbol, untyped] column, untyped value, String data) -> String?
      def totals_cell_problem(column, value, data)
        name = column[:name].to_s.inspect
        function = Elements::Enums.to_xml(:totals_row_function, column[:totals_row_function])
        if column[:totals_row_formula]
          "totals_row_formula: for the column #{name}" unless value.is_a?(Elements::Formula)
        elsif (number = TOTALS_FUNCTIONS[function])
          "totals_row_function: #{column[:totals_row_function].inspect} for the column #{name}, whose formula is SUBTOTAL(#{number},#{data})" unless totals_value?(value, number, data)
        elsif column[:totals_row_label]
          "totals_row_label: #{shown(column[:totals_row_label])} for the column #{name}" unless text?(value) && Ooxml::Utils.utf8_text(value.to_s) == Ooxml::Utils.utf8_text(column[:totals_row_label].to_s)
        else
          "no totals_row_function:, totals_row_formula:, or totals_row_label: for the column #{name}" unless value.nil? || text?(value)
        end
      end

      # Tells whether a totals cell with +value+ shows a total that Excel takes for the function with
      # +number+ of the cells +data+. The cells can be given by the name of the column, too. Excel
      # compares the text of the formula, and does not take $B$2:$B$3 for B2:B3.
      #: (untyped value, Integer number, String data) -> bool
      def totals_value?(value, number, data)
        return !value.nil? unless value.is_a?(Elements::Formula)

        given = value.expression.to_s[/\A=?SUBTOTAL\(#{number},(.+)\)\z/i, 1]
        !given.nil? && (given.include?("[") || given.casecmp?(data))
      end

      #: (untyped value) -> bool
      def text?(value)
        value.is_a?(String) || value.is_a?(Symbol) || value.is_a?(Elements::RichText)
      end

      # Tells whether a header cell with +value+ is the one of the column +name+. Excel compares them
      # without regard to case, and only the text of a cell counts: not a number that looks the same.
      # What a formula gives is not known here.
      #: (String name, untyped value) -> bool
      def header?(name, value)
        case value
        when Elements::Formula then true
        when String, Elements::RichText then unescaped(name).to_s.casecmp?(Ooxml::Utils.utf8_text(value.to_s)) || false
        else false
        end
      end

      # A line break is written as _x000a_, and counts as one character.
      #: (untyped text) -> String?
      def unescaped(text)
        Ooxml::Utils.read_line_breaks(text&.to_s)
      end

      #: (untyped value) -> String
      def shown_value(value)
        value.is_a?(String) || value.is_a?(Elements::RichText) ? shown(value) : "#{value} (#{value.class})"
      end

      #: (Elements::Formula formula, Hash[untyped, bool] shared, [Integer, Integer]? place) -> String?
      def range_problem(formula, shared, place)
        type = formula.type.to_s
        if formula.ref
          again = shared[formula.shared_index] if type == "shared"
          shared[formula.shared_index] = true if type == "shared"
          # The formula of a workbook is then written as one of the cell alone.
          return if type == "shared" && collecting?

          again ? "is a shared formula with the shared_index: #{formula.shared_index} of one before it" : place_problem(type, formula.ref, place)
        elsif type == "array" then ("is an array formula without ref:" unless formula.dynamic?)
        elsif type == "shared" && formula.expression.to_s.empty? && !shared[formula.shared_index] then "is a shared formula without ref:, and no cell before it gives one"
        end
      end

      # The range of an array formula has to start at the cell of the formula, and that of a shared
      # formula has to include it.
      #: (String type, String ref, [Integer, Integer]? place) -> String?
      def place_problem(type, ref, place)
        bounds = DslHelpers.parse_merge_bounds(ref)
        return unless bounds && place

        top, left, bottom, right = bounds
        cell = "#{Elements::Cell._column_letter(place[1])}#{place[0] + 1}"
        if type == "array"
          "is an array formula whose ref: #{ref} does not start at its cell #{cell}" unless [top, left] == place
        elsif type == "shared"
          "is a shared formula whose ref: #{ref} does not include its cell #{cell}" unless place[0].between?(top, bottom) && place[1].between?(left, right)
        end
      end

      # A text for a message, without the rest of a long one.
      #: (untyped text) -> String
      def shown(text)
        text = Ooxml::Utils.utf8_text(text.to_s)
        text.length > 60 ? "#{text[0, 60].inspect}..." : text.inspect
      end

      # Tells whether a formula of a cell is one in which nothing but its length has to be looked at.
      #: (untyped text) -> bool
      def plain_formula?(text)
        text.is_a?(String) && text.bytesize <= LIMITS.fetch(:formula) && Ooxml::Utils.utf8_text(text).match?(PLAIN)
      end

      # Returns what is wrong with the length that a formula has in the file, or nil.
      #: (String text) -> String?
      def long_problem(text)
        length_problem(:formula, Ooxml::FormulaNames.to_file(Ooxml::Utils.utf8_text(text).delete_prefix("="))) if text.bytesize > SHORT_FORMULA
      end

      # Warns about a formula with a mistake that 0.5.0 refuses.
      #: (String what, untyped text, ?Symbol place) -> void
      def warn_mistake(what, text, place = :cell)
        return if !text.is_a?(String) || collecting?

        text = Ooxml::Utils.utf8_text(text).delete_prefix("=")
        problem = Scan.new(text, place).problem || number_problem(text) || Neighbors.new(text, place).problem
        Deprecation.warn("#{what} #{problem}. Excel does not open a file with it, and version 0.5.0 will raise ArgumentError.", uplevel: nil) if problem
      end

      # Tells whether a formula has to be read to tell if it is one. This is called for each formula of a sheet.
      #: (String text) -> bool
      def doubtful?(text)
        text.bytesize > SHORT_FORMULA || text.include?(";") || text.include?("#") || text.count("(") != text.count(")") ||
          text.count('"').odd? || text.count("'").odd? || text.count("[{") != text.count("]}") || text.match?(DOUBTFUL)
      end
    end

    # Reads a formula once, from left to right.
    class Scan # :nodoc:
      #: (String text, Symbol place) -> void
      def initialize(text, place)
        @tokens = text.scan(TOKEN) #: Array[String]
        @place = place
        @open = [] #: Array[[String, bool]]
        @last = nil #: Symbol?
        @word = nil #: String?
        @space = false
      end

      # Returns the first mistake, or nil.
      #: () -> String?
      def problem
        @tokens.each_with_index do |token, index|
          if token.match?(/\A\s/)
            @space = true
            next
          end
          found = read(token, index)
          return found if found

          @space = false
        end
        return "ends with #{@tokens.reverse.find { |token| !token.match?(/\A\s/) }.inspect}" if @last == :operator

        "has a #{@open.last&.first.inspect} that is not closed" unless @open.empty?
      end

      private

      #: (String token, Integer index) -> String?
      def read(token, index)
        case token
        when "(", "{" then opening(token)
        when ")", "}" then closing(token)
        when "," then comma
        when ";" then semicolon
        when "]" then "has a \"]\" that nothing opens"
        when *PREFIX then prefix
        when *BINARY then binary(token)
        when '"', "'", "[" then "has #{NOT_CLOSED[token]} that is not closed"
        else value(token, index)
        end
      end

      # A "(" after a word is the one of a call.
      #: (String token) -> nil
      def opening(token)
        @open << [token, token == "(" && !@word.nil? && @last == :value]
        @last = :open
        nil
      end

      #: (String token) -> String?
      def closing(token)
        opener, = @open.pop
        return "has a #{token.inspect} that nothing opens" unless opener && CLOSING[opener] == token
        return "has an operator before #{token.inspect}" if @last == :operator

        @last = :value
        @word = nil
      end

      #: () -> String?
      def comma
        return "has an operator before a comma" if @last == :operator
        return "has a union of ranges, which Excel does not take here" if @place == :rule && !separates_arguments?

        @last = :comma
        nil
      end

      # Tells whether a comma here is one between the arguments of a call or the values of an array.
      #: () -> bool
      def separates_arguments?
        opener, call = @open.last
        call || opener == "{"
      end

      #: () -> String?
      def semicolon
        return "has a semicolon, where a file has a comma between arguments" unless @open.last&.first == "{"

        @last = :comma
        nil
      end

      #: () -> nil
      def prefix
        @last = :operator
        nil
      end

      #: (String token) -> String?
      def binary(token)
        return "has #{token.inspect} without a value before it" unless @last == :value

        @last = :operator
        nil
      end

      #: (String token, Integer index) -> String?
      def value(token, index)
        return "has a space between two values, which Excel does not take here" if @place == :rule && @space && @last == :value

        return "has a \"$\" without a reference" if token == "$" && !@tokens[index + 1]&.match?(WORD)

        @last = :value
        @word = token.match?(WORD) ? token : nil
        nil
      end
    end

    # Reads a formula in which {Scan} finds no mistake for what is missing between its values, or stands where no
    # value can.
    class Neighbors # :nodoc:
      NUMBER = /(?:[0-9]++(?:\.[0-9]*+)?+|\.[0-9]++)(?:[Ee][-+]?[0-9]++)?+(?![\p{L}\p{N}_.\\?])/
      TEXT = /"(?:[^"]|"")*+"/
      ERROR = %r{#[A-Za-z][A-Za-z0-9_/]*+[!?]?+}
      # An array and one of its constants. One that is not closed goes on to the end, so that it is read once.
      ARRAY = /\{(?:#{TEXT}|[^"}])*+(?:\}|\z|(?="))/
      ITEM = /\s*+(?:[-+]?#{NUMBER}|#{TEXT}|TRUE|FALSE|#{ERROR})\s*+/i
      ROW = /#{ITEM}(?:,#{ITEM})*+/
      ROWS = /\A\{#{ROW}(?:;#{ROW})*+\}\z/
      PART = %r{[\p{L}_\\][\p{L}\p{N}_.\\?]*+|[-+*/^&=,()]|#{NUMBER}|\s++|#{TEXT}|'(?:[^']|'')*+'|\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*+\])*+\]|#{ARRAY}|#{ERROR}|<>|<=|>=|[\p{L}\p{N}_.\\?]++|.}m
      LOGICAL = /\A(?:TRUE|FALSE)\z/i
      WHOLE_NUMBER = /\A#{NUMBER}\z/
      BROKEN_NUMBER = /\A[0-9.]++(?:E[0-9]*+)?\z/i
      KINDS = { "(" => :open, ")" => :close, "%" => :percent, "," => :comma, "@" => :at, "!" => :bang, "~" => :stray, "`" => :stray,
                **%w[+ - * / ^ & = < > <= >= <> :].to_h { |operator| [operator, :operator] } }.freeze
      # What a number or a word next to it is a part of a reference with, as in 1:3, $1, and TRUE!A1.
      REFERENCE = %w[: ! $].freeze
      private_constant(*constants(false))

      # A token, what it is, and whether white space is before it.
      Part = Struct.new(:text, :kind, :spaced)
      private_constant :Part

      #: (String text, Symbol place) -> void
      def initialize(text, place)
        @place = place
        @parts = [] #: Array[untyped]
        spaced = false
        text.scan(PART) do |token|
          @parts << Part.new(token, nil, spaced) unless (space = token.strip.empty?)
          spaced = space
        end
        @parts.each_with_index { |part, index| part.kind = kind(part.text, index.zero? ? nil : @parts[index - 1].text, @parts[index + 1]&.text) }
        # Whether each open parenthesis is the one of a call.
        @calls = [] #: Array[bool]
      end

      # Returns the first mistake, or nil.
      #: () -> String?
      def problem
        found = nil #: String?
        [nil, *@parts, nil].each_cons(2) { |left, right| break if (found = mistake(left, right)) }
        found
      end

      private

      #: (String token, String? before, String? after) -> Symbol
      def kind(token, before, after)
        KINDS[token] ||
          case token
          when /\A[\p{L}\p{N}_.\\]/ then word_kind(token, before, after)
          when /\A["{]./m then :constant
          when /\A'./m then :quoted
          else :other
          end
      end

      #: (String token, String? before, String? after) -> Symbol
      def word_kind(token, before, after)
        return :name if REFERENCE.include?(before) || REFERENCE.include?(after)
        return :constant if token.match?(LOGICAL) && !["(", "["].include?(after)
        return :name unless token.match?(/\A[0-9.]/)
        return :constant if token.match?(WHOLE_NUMBER)

        token.match?(BROKEN_NUMBER) ? :broken : :name
      end

      #: (untyped left, untyped right) -> String?
      def mistake(left, right)
        case right&.kind
        when :broken then return "has #{right.text}, which is neither a number nor a name"
        when :stray then return "has #{right.text.inspect}, which is no operator"
        when :constant
          found = array_mistake(right.text) if right.text.start_with?("{")
          return "has the array #{right.text[0, 30]}, #{found}" if found
        end
        missing_value(left, right) || missing_operator(left, right) || union_mistake(left, right).tap { track(left, right) }
      end

      #: (String text) -> String?
      def array_mistake(text)
        return "whose items are not all constants" unless text.match?(ROWS)

        "whose rows are not of one length" if text.gsub(TEXT, "").split(";").map { |row| row.count(",") }.uniq.size > 1
      end

      # Keeps which parentheses are open.
      #: (untyped left, untyped right) -> void
      def track(left, right)
        case right&.kind
        when :open then @calls << (!right.spaced && %i[name close other].include?(left&.kind))
        when :close then @calls.pop
        end
      end

      #: (untyped left, untyped right) -> String?
      def missing_value(left, right)
        ahead = [nil, :open, :comma, :operator, :at].include?(left&.kind)
        behind = [nil, :close, :comma, :operator, :percent, :bang].include?(right&.kind)
        case left&.kind
        when :at then return "has \"@\" without a value after it" if behind && !%w[+ -].include?(right&.text)
        when :bang then return "has \"!\" without a cell or a name after it" if behind
        when :quoted then return "has the sheet name #{left.text[0, 30]} without a \"!\" after it" if right.nil? || !["!", ":", "["].include?(right.text[0])
        when :open then return "has parentheses with nothing in them" if right&.kind == :close && !@calls.last
        end
        return "has \"%\" without a value before it" if ahead && right&.kind == :percent

        "has \"!\" without the name of a sheet before it" if ahead && right&.kind == :bang && @place != :name
      end

      #: (untyped left, untyped right) -> String?
      def missing_operator(left, right)
        return unless left && right && %i[constant name close percent].include?(left.kind)

        constant = %i[constant percent].include?(left.kind) || right.kind == :constant
        missing =
          case right.kind
          when :constant, :name then !right.spaced || constant
          when :open then constant
          when :at then !right.spaced
          end
        "has no operator before #{right.text[0, 30].inspect}" if missing
      end

      # A comma that is not between the arguments of a call joins ranges.
      #: (untyped left, untyped right) -> String?
      def union_mistake(left, right)
        return if @calls.last
        return "has a comma outside of a call without a range before it" if right&.kind == :comma && [nil, :open, :comma, :constant].include?(left&.kind)

        "has a comma outside of a call without a range after it" if left&.kind == :comma && [nil, :close, :constant].include?(right&.kind)
      end
    end
  end
end
