# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    # Finds the names of the sheets that formulas and the other texts of a workbook refer to.
    #
    # Every method that goes through a sheet or through the defined names yields the names in the same
    # places, so that what is done with one of them is done with all.
    #
    # @api private
    module SheetReferences
      WORD = %q([^\s'"!(),;:{}\[\]+\-*/^&=<>%#@$])
      # A String, an error value, a sheet or a run of sheets of another workbook, which no word is before, brackets with what follows them up to the "!" (a structured reference, or
      # another workbook), a sheet or a run of sheets in quotes, any other text in quotes, a sheet or a run of
      # sheets without quotes, and any other word. What follows a "!" or a "$" is no sheet.
      TOKEN = %r{
        "(?:[^"]|"")*+(?:"|\z) |
        \#[\p{L}\p{N}_/]*+[!?]?+ |
        (?<!#{WORD})\[[^\[\]']*+\]#{WORD}++(?::#{WORD}++)?+! |
        \[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*+\])*+\]?+#{WORD}*+!?+ |
        '(?<quoted>(?:[^']|'')*+)'! |
        '(?:[^']|'')*+(?:'|\z) |
        (?<![!$])(?<plain>#{WORD}++(?::#{WORD}++)?+)! |
        #{WORD}++
      }mx
      PLAIN = /\A[\p{L}_][\p{L}\p{Nd}_]*\z/
      LIKE_A_VALUE = /\A(?:R\d*(?:C\d*)?|C\d*|TRUE|FALSE)\z/i
      # The text of a link inside the workbook can begin with the "#" that a web address has there.
      LINK_START = /\A#/
      # The names of a series that refer to a cell, whether or not the workbook has the sheet they name: a
      # cell or a range with its sheet, a list of them in parentheses, and what Excel leaves of a reference
      # it lost.
      SERIES_NAME = /
        \A(?:\#REF!|\[\d+\][^!]*!|'(?:[^']|'')+'!|\([^()]*!\$?[A-Z]{1,3}\$?\d{1,7}\)\z|
        [^!]+!(?:\#REF!|\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)\z)
      /ix
      private_constant :WORD, :TOKEN, :PLAIN, :LIKE_A_VALUE, :LINK_START, :SERIES_NAME

      class << self
        # Returns +formula+ with the names that the block gives for those of its sheets, and the same object if it
        # gives none. A name in a String, in the brackets of a table, and of a sheet of another workbook is not
        # yielded. The first and the last sheet of a run ("First:Last!A1") are, and those between them have no name
        # there. A name that has quotes keeps them, and one that needs them gets them.
        #: (String formula) { (String) -> String? } -> String
        def renamed(formula)
          changed = false
          result = formula.gsub(TOKEN) do |text|
            match = Regexp.last_match #: MatchData
            quoted = match[:quoted]
            held = quoted ? quoted.gsub("''", "'") : match[:plain]
            next text if held.nil? || held.include?("[")

            names = held.split(":")
            # A cell before the colon is the first one of a range that ends in the sheet: "A1:Data!B2".
            cell = names.shift if quoted.nil? && names.size == 2 && DslHelpers.canonical_range(names.first)
            given = names.map { |name| yield(name) || name }
            next text if given == names

            changed = true
            joined = given.join(":")
            joined = DslHelpers.quote_sheet_name(joined) if quoted || !given.all? { |name| plain?(name) }
            [cell && "#{cell}:", joined, "!"].join
          end
          changed ? result : formula
        end

        # Returns +sheet+ with the names that the block gives for those of the sheets it refers to, and the same
        # object if it gives none. What does not change is the same object too. The block is given the name, what
        # refers to it, and the index of the row and of the column of the cell if it is a formula of a cell.
        #: (Elements::Worksheet sheet, Array[String?] sheet_names) { (String, Symbol, Integer?, Integer?) -> String? } -> Elements::Worksheet
        def in_sheet(sheet, sheet_names, &)
          rows = in_rows(sheet.rows, &)
          # The cells with their links are those of the new rows, and the errors and the dimension do not depend on a formula.
          sheet = sheet.with(rows: rows, dimension: sheet.dimension, errors: sheet.errors) unless rows.equal?(sheet.rows)
          parts = {
            hyperlinks: mapped(sheet.hyperlinks) { |link| in_link(link, &) },
            data_validations: mapped(sheet.data_validations) { |rule| in_attributes(rule, :data_validation, %i[formula1 formula2], &) },
            conditional_formats: mapped(sheet.conditional_formats) { |rule| in_conditional_format(rule, &) },
            charts: mapped(sheet.charts) { |chart| in_chart(chart, sheet_names, &) },
            pivot_tables: mapped(sheet.pivot_tables) { |pivot_table| in_pivot_table(pivot_table, &) },
            sparkline_groups: mapped(sheet.sparkline_groups) { |group| in_list(group, :sparklines) { |line| in_attributes(line, :sparkline, %i[formula], &) } },
            tables: mapped(sheet.tables) { |table| in_list(table, :columns) { |column| in_attributes(column, :table, %i[calculated_column_formula totals_row_formula], &) } },
            shapes: mapped(sheet.shapes) { |shape| in_attributes(shape, :shape, %i[text_link], &) }
          }.reject { |name, list| list.equal?(sheet.public_send(name)) }
          area = in_text(sheet.print_area, :print_area, &)
          parts[:print_area] = area unless area.equal?(sheet.print_area)
          parts.empty? ? sheet : sheet.with(**parts)
        end

        # Returns +names+, the defined names of a workbook, as {in_sheet} returns a sheet.
        #: (Array[Elements::DefinedName] names) { (String, Symbol, Integer?, Integer?) -> String? } -> Array[Elements::DefinedName]
        def in_defined_names(names, &)
          mapped(names) do |name|
            local = name.local_sheet_name && yield(name.local_sheet_name, :defined_name, nil, nil)
            name = name.with(local_sheet_id: name.local_sheet_id, local_sheet_name: local) if local
            in_attributes(name, :defined_name, %i[value], &)
          end
        end

        # Returns +place+, the name of a thing on a sheet, "Sheet!Name", with the name that the block gives for the
        # sheet, and the same object if it gives none. The name of the sheet has no quotes there, whatever is in it, or
        # keeps those it has.
        #: (String place) { (String) -> String? } -> String
        def renamed_place(place)
          sheet, mark, name = place.rpartition("!")
          given = yield(DslHelpers.unquoted_sheet_name(sheet)) or return place
          [sheet.start_with?("'") ? DslHelpers.quote_sheet_name(given) : given, mark, name].join
        end

        # Returns +titles+, those of the parts of a workbook in its properties, with the name that the block gives for
        # the sheet among them, which come first, and for the sheet of a defined name.
        #: (Array[String] titles) { (String) -> String? } -> Array[String]
        def in_titles(titles, &)
          sheet = titles.index(&)
          given = titles.each_with_index.map { |title, index| (yield title if index == sheet) || renamed_place(title, &) }
          given == titles ? titles : given
        end

        # Returns whether a reference can have the name of a sheet without quotes. Excel also takes some others
        # so, and every name with them.
        #: (String name) -> bool
        def plain?(name)
          name.match?(PLAIN) && !name.match?(LIKE_A_VALUE) && !DslHelpers.canonical_range(name)
        end

        # Returns whether the name of a series refers to cells: "S!$B$1", "'My Sheet'!B1", or a defined name with
        # one of the sheets of the workbook, "S!Total", or with the workbook, "[0]!Total".
        #: (String name, Array[String?] sheet_names) -> bool
        def series_name?(name, sheet_names)
          return true if name.match?(SERIES_NAME)

          sheet, _, defined_name = name.partition("!")
          defined_name.match?(/\A[^\s!]+\z/) && !DslHelpers.sheet_place(sheet_names, sheet).nil?
        end

        private

        # Returns +list+ with what the block returns for its items, or +list+ itself if it returns each of them.
        #: [T] (Array[T] list) { (T) -> T } -> Array[T]
        def mapped(list, &)
          items = list.map(&)
          items.each_with_index.all? { |item, index| item.equal?(list[index]) } ? list : items
        end

        #: (untyped text, Symbol what, ?Integer? row, ?Integer? column) { (String, Symbol, Integer?, Integer?) -> String? } -> untyped
        def in_text(text, what, row = nil, column = nil)
          text.is_a?(String) && text.include?("!") ? renamed(text) { |name| yield name, what, row, column } : text
        end

        # Returns +object+ with its texts of the names +keys+ as {in_text} returns them.
        #: (untyped object, Symbol what, Array[Symbol] keys) { (String, Symbol, Integer?, Integer?) -> String? } -> untyped
        def in_attributes(object, what, keys, &)
          changes = keys.to_h { |key| [key, in_text(object.public_send(key), what, &)] }
          changes.reject! { |key, text| text.equal?(object.public_send(key)) }
          changes.empty? ? object : object.with(**changes)
        end

        # Returns +object+ with what the block returns for the items of its list of the name +key+.
        #: (untyped object, Symbol key) { (untyped) -> untyped } -> untyped
        def in_list(object, key, &)
          list = object&.public_send(key) or return object
          items = mapped(list, &)
          items.equal?(list) ? object : object.with(key => items)
        end

        #: (Array[Elements::Row] rows) { (String, Symbol, Integer?, Integer?) -> String? } -> Array[Elements::Row]
        def in_rows(rows, &)
          mapped(rows) do |row|
            in_list(row, :cells) do |cell|
              formula = cell.formula or next cell
              expression = in_text(formula.expression, :formula, cell.row_index, cell.column_index, &)
              expression.equal?(formula.expression) ? cell : cell.with(formula: formula.with(expression: expression))
            end
          end
        end

        #: (Elements::Hyperlink link) { (String, Symbol, Integer?, Integer?) -> String? } -> Elements::Hyperlink
        def in_link(link, &)
          location = link.location.to_s
          place = location.sub(LINK_START, "")
          changed = in_text(place, :hyperlink, &)
          changed.equal?(place) ? link : link.with(location: "#{location[LINK_START]}#{changed}")
        end

        #: (Elements::ConditionalFormat rule) { (String, Symbol, Integer?, Integer?) -> String? } -> Elements::ConditionalFormat
        def in_conditional_format(rule, &)
          changes = %i[color_scale data_bar icon_set].to_h do |key|
            [key, in_list(rule.public_send(key), :thresholds) { |threshold| in_attributes(threshold, :conditional_format, %i[value], &) }]
          end
          changes[:formulas] = rule.formulas && mapped(rule.formulas) { |formula| in_text(formula, :conditional_format, &) }
          changes.reject! { |key, value| value.equal?(rule.public_send(key)) }
          changes.empty? ? rule : rule.with(**changes)
        end

        # The name of a series is a text unless it has the form of a reference.
        #: (Elements::Chart chart, Array[String?] sheet_names) { (String, Symbol, Integer?, Integer?) -> String? } -> Elements::Chart
        def in_chart(chart, sheet_names, &)
          in_list(chart, :series) do |series|
            keys = %i[categories values bubble_sizes]
            keys << :name if series.name && series_name?(series.name.delete_prefix("="), sheet_names)
            series = in_attributes(series, :chart, keys, &)
            in_list(series, :error_bars) { |bars| in_attributes(bars, :chart, %i[plus minus], &) }
          end
        end

        #: (Elements::PivotTable pivot_table) { (String, Symbol, Integer?, Integer?) -> String? } -> Elements::PivotTable
        def in_pivot_table(pivot_table)
          cache = pivot_table.cache
          name = cache&.source_sheet or return pivot_table
          given = yield name, :pivot_table, nil, nil
          given.nil? || given == name ? pivot_table : pivot_table.with(cache: cache.with(source_sheet: given))
        end
      end
    end
  end
end
