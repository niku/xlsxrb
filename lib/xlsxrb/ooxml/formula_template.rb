# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    # A formula cut at its relative references, which gives the text that the formula has in other
    # cells. The cells of a shared formula need one for each of them, so the formula is cut once.
    #
    # @api private
    class FormulaTemplate
      # What a formula has that looks like a reference: text and quoted sheet names, the columns of a
      # table in brackets, where an apostrophe escapes the next character, a range of whole columns or
      # rows, and the reference of a cell. A name such as Tax.A1 has letters, digits, or a period around
      # what would be a reference.
      TOKEN_RE = /
        (?<kept>"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?>'.|[^\[\]']|\[(?>'.|[^\[\]'])*\])*+\])|
        (?<![[:word:].\\$])(?:
          (?<col_from>\$?[A-Za-z]{1,3}):(?<col_to>\$?[A-Za-z]{1,3})|
          (?<row_from>\$?\d{1,7}):(?<row_to>\$?\d{1,7})|
          (?<col>\$?[A-Za-z]{1,3})(?<row>\$?\d+)
        )(?![[:word:].(!])
      /x
      ROWS = 1_048_576
      COLUMNS = 16_384
      private_constant :TOKEN_RE, :ROWS, :COLUMNS

      # @rbs @formula: String
      # @rbs @parts: Array[String | Integer | [Integer, String]]

      #: (String formula) -> void
      def initialize(formula)
        @formula = formula
        # A String stays as it is, an Integer is the 0-based index of a relative row, and an Array
        # has the 0-based index of a relative column and its letters.
        @parts = [+""]
        pos = 0
        formula.scan(TOKEN_RE) do
          match = ::Regexp.last_match #: MatchData
          from, to = match.byteoffset(0)
          text(formula.byteslice(pos, from - pos).to_s)
          pos = to
          reference(match)
        end
        text(formula.byteslice(pos..).to_s)
      end

      # Returns the formula with its relative references moved. One that leaves the worksheet comes back
      # in on the other side, as Excel reads a shared formula.
      #: (Integer row_delta, Integer column_delta) -> String
      def shift(row_delta, column_delta)
        return @formula if row_delta.zero? && column_delta.zero?

        @parts.each_with_object(+"") do |part, moved|
          moved << case part
                   when String then part
                   when Integer then (((part + row_delta) % ROWS) + 1).to_s
                   else column_delta.zero? ? part[1] : Elements::Cell._column_letter((part[0] + column_delta) % COLUMNS)
                   end
        end
      end

      private

      #: (String text) -> void
      def text(text)
        last = @parts.last
        last.is_a?(String) ? last << text : @parts << +text
      end

      # Adds the parts of a reference, or its text when a part of it is outside a worksheet.
      #: (MatchData match) -> void
      def reference(match)
        columns = [match[:col_from], match[:col_to], match[:col]].compact
        rows = [match[:row_from], match[:row_to], match[:row]].compact
        parts = [*columns.map { |column| column_part(column) }, *rows.map { |row| row_part(row) }]
        return text(match[0].to_s) if parts.empty? || parts.include?(nil)

        parts.each_with_index do |part, index|
          text(":") if index.positive? && match[:col].nil?
          part.is_a?(String) ? text(part) : @parts << part #: untyped
        end
      end

      #: (String column) -> (String | [Integer, String])?
      def column_part(column)
        index = Elements::Cell._column_index(column.delete("$"))
        return unless index && index < COLUMNS

        column.start_with?("$") ? column : [index, column]
      end

      #: (String row) -> (String | Integer)?
      def row_part(row)
        number = row.delete("$").to_i
        return unless number.between?(1, ROWS)

        row.start_with?("$") ? row : number - 1
      end
    end
  end
end
