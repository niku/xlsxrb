# frozen_string_literal: true

# rbs_inline: enabled

require "stringio"
require_relative "xml_builder"
require_relative "formula_template"

module Xlsxrb
  module Ooxml
    # Generates worksheet XML for a list of rows.
    # Supports streaming: rows can be written one at a time.
    class WorksheetWriter
      SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
      DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

      COLUMN_LETTERS = (0...16_384).map do |index|
        result = +""
        i = index
        loop do
          result.prepend(("A".ord + (i % 26)).chr)
          i = (i / 26) - 1
          break if i.negative?
        end
        result.freeze
      end.freeze

      INTEGER_STRINGS = (0..65_535).map { |n| -n.to_s }.freeze

      # The start of a cell of each column, up to the letters of its reference.
      CELL_OPENS = COLUMN_LETTERS.map { |col_ref| -%(<c r="#{col_ref}) }.freeze
      private_constant :CELL_OPENS

      # The end of the cell of a number of ten-thousandths: the decimal point, the digits after it as
      # Float#to_s writes them, without the zeros at the end and "0" for a whole number, and the end tags.
      FRACTION_ENDS = (0..9_999).map { |n| -".#{n.zero? ? "0" : format("%04d", n).sub(/0+\z/, "")}</v></c>" }.freeze
      # The last four digits of a number that has more.
      LAST_DIGITS = (0..9_999).map { |n| -format("%04d", n) }.freeze
      private_constant :FRACTION_ENDS, :LAST_DIGITS

      # The on/off properties of a rich text run (CT_RPrElt): the key of the font, and the element
      # written when it is true and when it is false. A key that is nil writes nothing.
      RUN_FONT_FLAGS = [
        [:bold, "<b/>", '<b val="0"/>'],
        [:italic, "<i/>", '<i val="0"/>'],
        [:strike, "<strike/>", '<strike val="0"/>'],
        [:outline, "<outline/>", '<outline val="0"/>'],
        [:shadow, "<shadow/>", '<shadow val="0"/>'],
        [:condense, "<condense/>", '<condense val="0"/>'],
        [:extend, "<extend/>", '<extend val="0"/>']
      ].each(&:freeze).freeze

      # Matches a value that claims to be a Time through is_a? without being one, such as
      # ActiveSupport::TimeWithZone, which `when Time` does not match. The writers try it
      # after their Time and Date branches, so other values never reach it. Such a value
      # is written as the Time that to_time gives.
      # @api private
      module TimeLike
        #: (untyped value) -> bool
        def self.===(value) = value.is_a?(Time)

        # A Time with the value's year, month, day, hour, minute, second, and UTC offset,
        # which keeps its wall clock.
        #: (untyped value) -> Time
        def self.to_time(value)
          seconds = value.sec + (value.respond_to?(:subsec) ? value.subsec : 0)
          Time.new(value.year, value.month, value.day, value.hour, value.min, seconds, value.utc_offset)
        end
      end

      # What the cells with one style have between their reference and their value. The styles of a row are an
      # Array with one of these for each column, which rows with the same styles share, so that no style is
      # looked up for a cell.
      # @api private
      class CellStyle
        # @return [Integer, nil] The id of the style.
        attr_reader :id
        # @return [Symbol, String, Integer, nil] The style as it is given for the cell or the row.
        attr_reader :name
        # @return [Integer, nil] The column that gives the style.
        attr_reader :column_index
        # @return [String] The attribute of the style with the quote that ends the reference, or "" without a style.
        attr_reader :attribute
        # @return [String] What a number, and a shared string, has between its reference and its value.
        attr_reader :number_start, :text_start
        # @return [String, nil] The end of an empty cell. One that has its style from the row or the column is not written.
        attr_reader :empty_end
        # @return [String, nil] The number_start of a Date, a Time, and a {TimeLike}, set with the first one, for which
        #   a style with a number format may have to be registered.
        attr_accessor :date_start, :time_start, :time_like_start

        #: (Integer? style_id, ?name: untyped, ?column_index: Integer?, ?own: bool) -> void
        def initialize(style_id, name: nil, column_index: nil, own: false)
          @id = style_id
          @name = name
          @column_index = column_index
          @attribute = style_id ? -%(" s="#{style_id}) : ""
          @number_start = CellStyle.number_start(style_id)
          @text_start = -%(#{@attribute}" t="s"><v>)
          @empty_end = -%(#{@attribute}"/>) if own
          @date_start = @time_start = @time_like_start = nil
        end

        #: (Integer? style_id) -> String
        def self.number_start(style_id) = style_id ? -%(" s="#{style_id}"><v>) : '"><v>'
      end

      # How many cells the styles of rows that are kept have together.
      ROW_STYLES_LIMIT = 262_144
      private_constant :CellStyle, :ROW_STYLES_LIMIT

      # The attribute of a cell whose formula spills. It is the number of the only entry in xl/metadata.xml.
      CELL_METADATA = ' cm="1"'
      private_constant :CELL_METADATA

      # Writes the criteria of one column of a filter, which a sheet and a table have in the same form.
      # @api private
      #: (XmlBuilder builder, Integer col_id, Hash[Symbol, untyped] filter) -> void
      def self.write_filter_column(builder, col_id, filter)
        fc_attrs = { colId: col_id.to_s }
        fc_attrs[:hiddenButton] = "1" if filter[:hidden_button]
        fc_attrs[:showButton] = "0" if filter[:show_button] == false
        builder.open_tag("filterColumn", fc_attrs)
        case filter[:type]
        when :filters
          f_attrs = {}
          f_attrs[:blank] = "1" if filter[:blank]
          f_attrs[:calendarType] = Elements::Enums.to_xml(:calendar_type, filter[:calendar_type]) if filter[:calendar_type]
          values = filter[:values] || []
          date_items = filter[:date_group_items] || []
          if values.any? || date_items.any?
            builder.open_tag("filters", f_attrs)
            values.each { |val| builder.empty_tag("filter", { val: val.to_s }) }
            date_items.each do |dg|
              dg_attrs = { dateTimeGrouping: Elements::Enums.to_xml(:date_time_grouping, dg[:date_time_grouping]).to_s }
              dg_attrs[:year] = dg[:year].to_s if dg[:year]
              dg_attrs[:month] = dg[:month].to_s if dg[:month]
              dg_attrs[:day] = dg[:day].to_s if dg[:day]
              dg_attrs[:hour] = dg[:hour].to_s if dg[:hour]
              dg_attrs[:minute] = dg[:minute].to_s if dg[:minute]
              dg_attrs[:second] = dg[:second].to_s if dg[:second]
              builder.empty_tag("dateGroupItem", dg_attrs)
            end
            builder.close_tag("filters")
          else
            builder.empty_tag("filters", f_attrs)
          end
        when :custom
          if filter[:filters]
            c_attrs = {}
            c_attrs[:and] = "1" if filter[:and]
            builder.open_tag("customFilters", c_attrs)
            filter[:filters].each do |cf|
              builder.empty_tag("customFilter", { operator: Elements::Enums.to_xml(:filter_operator, cf[:operator]), val: cf[:value].to_s })
            end
          else
            builder.open_tag("customFilters")
            builder.empty_tag("customFilter", { operator: Elements::Enums.to_xml(:filter_operator, filter[:operator]), val: filter[:value].to_s })
          end
          builder.close_tag("customFilters")
        when :dynamic
          d_attrs = { type: Elements::Enums.to_xml(:dynamic_filter_type, filter[:dynamic_type]).to_s }
          d_attrs[:val] = filter[:value].to_s unless filter[:value].nil?
          d_attrs[:valIso] = filter[:value_iso].to_s if filter[:value_iso]
          d_attrs[:maxVal] = filter[:max_value].to_s unless filter[:max_value].nil?
          d_attrs[:maxValIso] = filter[:max_value_iso].to_s if filter[:max_value_iso]
          builder.empty_tag("dynamicFilter", d_attrs)
        when :top10
          t_attrs = {}
          t_attrs[:top] = filter[:top] ? "1" : "0" unless filter[:top].nil?
          t_attrs[:percent] = filter[:percent] ? "1" : "0" unless filter[:percent].nil?
          t_attrs[:val] = filter[:value].to_s if filter[:value]
          t_attrs[:filterVal] = filter[:filter_value].to_s unless filter[:filter_value].nil?
          builder.empty_tag("top10", t_attrs)
        when :color_filter
          cf_attrs = {}
          cf_attrs[:dxfId] = filter[:differential_format_id].to_s unless filter[:differential_format_id].nil?
          cf_attrs[:cellColor] = "0" if filter[:cell_color] == false
          builder.empty_tag("colorFilter", cf_attrs)
        when :icon_filter
          ic_attrs = {}
          ic_attrs[:iconSet] = Elements::Enums.to_xml(:cf_icon_set, filter[:icon_set]) if filter[:icon_set]
          ic_attrs[:iconId] = filter[:icon_id].to_s unless filter[:icon_id].nil?
          builder.empty_tag("iconFilter", ic_attrs)
        end
        builder.close_tag("filterColumn")
      end

      # Writes the scenarios of the What-If Analysis of a sheet.
      # @api private
      #: (XmlBuilder xml, Hash[Symbol, untyped] sheet_scenarios) -> void
      def self.write_scenarios(xml, sheet_scenarios)
        xml.tag(
          "scenarios",
          {
            current: sheet_scenarios[:current],
            show: sheet_scenarios[:show],
            sqref: sheet_scenarios[:sqref]
          }
        ) do
          (sheet_scenarios[:scenarios] || []).each do |sc|
            xml.tag(
              "scenario",
              {
                name: sc[:name] || "",
                locked: (1 if sc[:locked]),
                hidden: (1 if sc[:hidden]),
                count: (sc[:input_cells].size if sc[:input_cells]&.any?),
                user: sc[:user],
                comment: sc[:comment]
              }
            ) do
              (sc[:input_cells] || []).each do |ic|
                xml.empty_tag(
                  "inputCells",
                  {
                    r: ic[:r] || "",
                    val: ic[:val].to_s,
                    deleted: (1 if ic[:deleted]),
                    undone: (1 if ic[:undone]),
                    numFmtId: ic[:number_format_id]
                  }
                )
              end
            end
          end
        end
      end

      # Writes the settings of the last consolidation of data into a sheet.
      # @api private
      #: (XmlBuilder xml, Hash[Symbol, untyped] data_consol) -> void
      def self.write_data_consolidate(xml, data_consol)
        attrs = {
          function: (data_consol[:function] if data_consol[:function] && data_consol[:function] != "sum"),
          startLabels: (1 if data_consol[:start_labels]),
          leftLabels: (1 if data_consol[:left_labels]),
          topLabels: (1 if data_consol[:top_labels]),
          link: (1 if data_consol[:link])
        }
        refs = data_consol[:data_refs] || []
        if refs.empty?
          xml.empty_tag("dataConsolidate", attrs)
        else
          xml.tag("dataConsolidate", attrs) do
            xml.tag("dataRefs", { count: refs.size }) do
              refs.each do |r|
                xml.empty_tag("dataRef", { ref: r[:ref], name: r[:name], sheet: r[:sheet] })
              end
            end
          end
        end
      end

      # Writes the sort state of a sheet or a table.
      # @api private
      #: (XmlBuilder builder, Hash[Symbol, untyped] sort_state) -> void
      def self.write_sort_state(builder, sort_state)
        ss_attrs = { ref: sort_state[:ref] }
        ss_attrs[:columnSort] = "1" if sort_state[:column_sort]
        ss_attrs[:caseSensitive] = "1" if sort_state[:case_sensitive]
        ss_attrs[:sortMethod] = Elements::Enums.to_xml(:sort_method, sort_state[:sort_method]) if sort_state[:sort_method]
        builder.open_tag("sortState", ss_attrs)
        (sort_state[:conditions] || []).each do |sc|
          sc_attrs = { ref: sc[:ref] }
          sc_attrs[:descending] = "1" if sc[:descending]
          sc_attrs[:sortBy] = Elements::Enums.to_xml(:sort_by, sc[:sort_by]) if sc[:sort_by]
          sc_attrs[:customList] = sc[:custom_list].to_s if sc[:custom_list]
          sc_attrs[:dxfId] = sc[:differential_format_id].to_s unless sc[:differential_format_id].nil?
          sc_attrs[:iconSet] = Elements::Enums.to_xml(:cf_icon_set, sc[:icon_set]) if sc[:icon_set]
          sc_attrs[:iconId] = sc[:icon_id].to_s unless sc[:icon_id].nil?
          builder.empty_tag("sortCondition", sc_attrs)
        end
        builder.close_tag("sortState")
      end

      def initialize(io, date1904: false)
        @io = io
        @date1904 = date1904 ? true : false
        @builder = XmlBuilder.new(@io)
        @row_buffer = String.new(capacity: 65_536)
        @id_styles = {} # style id => CellStyle, for the cells of a workbook in memory
        @date_style_resolver = nil
        @style_map = nil
        forget_style_ids
        @strict_excel_mode = false
        @shared_formulas = {} #: Hash[untyped, bool]
        @shared_masters = {} #: Hash[Integer, [FormulaTemplate, Integer, Integer, Array[Integer]]]
        @dynamic_formulas = false
      end

      # Goes on with the shared formulas of +writer+, which wrote the rows of the sheet before. A cell of
      # these rows gives the text for the cells that only have the number of a shared formula.
      # @api private
      #: (WorksheetWriter writer) -> void
      def take_shared_formulas(writer)
        @shared_formulas = writer.shared_formulas
        @shared_masters = writer.shared_masters
      end

      # Returns whether a formula was written that spills its results, which needs the part xl/metadata.xml.
      # @api private
      #: () -> bool
      def dynamic_formulas?
        @dynamic_formulas
      end

      # Makes the row writers reject text longer than a cell holds (32,767 characters),
      # as the strict Excel mode of the caller asks.
      # @api private
      #: (bool strict) -> void
      def strict_excel_mode=(strict)
        @strict_excel_mode = strict ? true : false
      end

      # Sets what gives the style id of a cell with a date or a time, so that a style without a number format
      # can be given its variant with one. It is called with the value, the style id, the style as it is given
      # for the cell or the row, the column that gives the style, and whether the value is the result of a
      # formula. It returns nil for a cell without a style.
      # @api private
      #: (untyped resolver) -> void
      attr_writer :date_style_resolver

      def set_column_style(col_index, style_id)
        @column_styles ||= {}
        @column_styles[col_index] = style_id
        forget_style_ids
      end

      # Drops the resolved styles of columns, rows, and cells, for a caller that changed the style id a name in
      # the style map stands for.
      # @api private
      #: () -> void
      def forget_style_ids
        @last_styles = nil # The styles of the cells of the last row, for the two that follow
        @last_cell_styles = nil
        @last_row_style = nil
        @own_styles = {} #: Hash[untyped, CellStyle | false]
        @inherited_styles = {} #: Hash[untyped, Array[CellStyle]]
        @row_styles = {} # row style => { cell styles => Array[CellStyle] }
        @row_styles_size = 0
      end

      # Write the worksheet header. Call once before writing rows.
      # Options for pre-sheetData elements:
      #   sheet_properties: Hash of sheet-level properties (:tab_color, etc.)
      #   freeze_pane: { row:, col:, state: :frozen }
      #   split_pane: { x_split:, y_split:, top_left_cell: }
      #   selection: { active_cell:, sqref:, pane: }
      #   sheet_view: Hash of sheet view properties
      def start(columns: [], sheet_properties: nil, freeze_pane: nil, split_pane: nil, selection: nil, sheet_view: nil, sheet_format: nil)
        return if @started

        @started = true
        sheet_properties = sheet_properties.to_h if sheet_properties.is_a?(Elements::MetadataRecord)
        sheet_format = sheet_format.to_h if sheet_format.is_a?(Elements::MetadataRecord)
        freeze_pane = freeze_pane.to_h if freeze_pane.is_a?(Elements::MetadataRecord)
        split_pane = split_pane.to_h if split_pane.is_a?(Elements::MetadataRecord)
        selection = selection.to_h if selection.is_a?(Elements::MetadataRecord)
        sheet_view = sheet_view.to_h if sheet_view.is_a?(Elements::MetadataRecord)
        @sheet_properties = sheet_properties
        @sheet_format = sheet_format
        @builder.declaration
        @builder.open_tag("worksheet", { xmlns: SSML_NS, "xmlns:r": DOC_REL_NS })

        @column_styles ||= {}
        if columns && !columns.empty?
          columns.each do |col|
            if col.is_a?(Elements::Column)
              s = col.style_index
              min = col.unmapped_data[:min] ? col.unmapped_data[:min] - 1 : col.index
              max = col.unmapped_data[:max] ? col.unmapped_data[:max] - 1 : (col.end_index || col.index)
            else
              s = col[:style_index] || col[:style]
              min = col[:min] ? col[:min] - 1 : (col[:index] || 0)
              max = col[:max] ? col[:max] - 1 : (col[:index] || min)
            end
            next unless s

            (min..max).each { |i| @column_styles[i] = s }
          end
        end
        @column_styles = nil if @column_styles.empty?
        forget_style_ids

        write_sheet_properties(sheet_properties) if sheet_properties && !sheet_properties.empty?
        write_sheet_views(freeze_pane: freeze_pane, split_pane: split_pane, selection: selection, sheet_view: sheet_view) if freeze_pane || split_pane || selection || (sheet_view && !sheet_view.empty?)
        write_sheet_format_pr(sheet_format) if sheet_format && !sheet_format.empty?
        write_columns(columns) unless columns.empty?

        @builder.open_tag("sheetData")
      end

      # Write a single row. Automatically calls start if needed. A text that +sst_index+ does not
      # have yet is added to it and to +sst+, or is written into the cell when +sst+ is nil.
      def write_row(row_index, cells, attrs: {}, unmapped: [], sst_index: nil, sst: nil)
        start unless @started

        row_num = row_index + 1
        row_num_str = row_num.to_s
        buf = @row_buffer ||= String.new(capacity: 65_536)
        buf << '<row r="' << row_num_str << '"'
        buf << ' s="' << attrs[:style_index].to_s << '" customFormat="1"' if attrs[:style_index].is_a?(Integer)
        if attrs[:height]
          buf << ' ht="' << escape_xml(attrs[:height]) << (attrs[:custom_height] == false ? '"' : '" customHeight="1"')
        elsif attrs[:custom_height]
          buf << ' customHeight="1"'
        end
        buf << ' hidden="1"' if attrs[:hidden]
        buf << ' collapsed="1"' if attrs[:collapsed]
        buf << ' outlineLevel="' << escape_xml(attrs[:outline_level]) << '"' if attrs[:outline_level]
        buf << ">"

        row_style = resolve_style_id(attrs[:style_index], nil)
        id_styles = @id_styles
        cells.each do |cell|
          row_ref = ""
          open = nil
          if cell.is_a?(Elements::Cell)
            value = cell.value
            cell_style_id = cell.style_index
            col_idx = cell.column_index
            # The column and the row are written one after the other, which needs no String for the two.
            if cell.row_index == row_index && col_idx >= 0 && (col_ref = COLUMN_LETTERS[col_idx])
              row_ref = row_num_str
              open = CELL_OPENS[col_idx]
            else
              col_ref = cell.ref
            end
            formula = cell.formula
            formula_ca = false
            cell_type_val = nil
          elsif cell.is_a?(Hash)
            value = cell[:value]
            cell_style_id = cell[:style_index]
            col_idx = cell[:column_index]
            col_ref = if cell[:ref]
                        escape_xml(cell[:ref])
                      elsif col_idx
                        "#{column_letter(col_idx)}#{row_num_str}"
                      end
            formula = cell[:formula]
            formula_ca = cell[:formula_ca]
            cell_type_val = cell[:type] && escape_xml(cell[:type])
          else
            value = cell
            cell_style_id = nil
            col_idx = nil
            col_ref = nil
            formula = nil
            formula_ca = false
            cell_type_val = nil
          end

          cell_style_id = resolve_style_id(cell_style_id, nil)
          style_id = cell_style_id.nil? ? (row_style || (@column_styles && col_idx && resolve_style_id(@column_styles[col_idx], nil))) : cell_style_id
          style_id = nil if !style_id.is_a?(Integer) || (cell_style_id.nil? && cell.is_a?(Elements::Cell) && cell._unstyled_in_file?)

          raise DslHelpers.unsupported_cell_value(value, "#{col_ref}#{row_ref}") if value.is_a?(Float) && !value.finite?

          # Fast path for common cells, styled or not
          if !formula && !cell_type_val
            style = id_styles[style_id] ||= CellStyle.new(style_id)
            s_attr = style.attribute
            case value
            when Integer
              append_integer_cell(buf, open || %(<c r="#{col_ref}), row_ref, style.number_start, value)
              next
            when Float
              append_float_cell(buf, open || %(<c r="#{col_ref}), row_ref, style.number_start, value)
              next
            when String
              if sst_index && (idx = shared_string_index(value, sst_index, sst))
                buf.append_as_bytes(open || %(<c r="#{col_ref}), row_ref, style.text_start, INTEGER_STRINGS[idx] || idx.to_s, "</v></c>")
                next
              end
            when true
              buf << '<c r="' << col_ref << row_ref << s_attr << '" t="b"><v>1</v></c>'
              next
            when false
              buf << '<c r="' << col_ref << row_ref << s_attr << '" t="b"><v>0</v></c>'
              next
            when nil
              # An empty cell keeps only its own style, not the row or column style.
              if cell_style_id.is_a?(Integer)
                buf << '<c r="' << col_ref << row_ref << '" s="' << cell_style_id.to_s << '"/>'
              else
                buf << '<c r="' << col_ref << row_ref << '"/>'
              end
              next
            when DateTime
              serial = Xlsxrb::Ooxml::Utils.datetime_to_serial(value, date1904: @date1904)
              buf << '<c r="' << col_ref << row_ref << s_attr << '"><v>' << serial.to_s << "</v></c>"
              next
            when Date
              serial = Xlsxrb::Ooxml::Utils.date_to_serial(value, date1904: @date1904)
              buf << '<c r="' << col_ref << row_ref << s_attr << '"><v>' << serial.to_s << "</v></c>"
              next
            end
          end

          if value.nil? && formula.nil?
            if cell_style_id.is_a?(Integer)
              buf << '<c r="' << col_ref << row_ref << '" s="' << cell_style_id.to_s << '"/>'
            else
              buf << '<c r="' << col_ref << row_ref << '"/>'
            end
            next
          end

          xml_val = value
          type = cell_type_val
          formula_type = nil
          formula_ref = nil
          formula_si = nil

          if formula
            if formula.is_a?(Xlsxrb::Elements::Formula)
              formula = placed_formula(formula, "#{col_ref}#{row_ref}") if formula.type
              formula_expr = formula.expression
              formula_ca = formula.calculate_always?
              formula_type = formula.type
              formula_ref = formula.ref
              formula_si = formula.shared_index
              xml_val = formula.cached_value.nil? ? value : formula.cached_value
            elsif formula.is_a?(Hash)
              formula_expr = formula[:formula] || formula[:expression]
              formula_ca = formula[:calculate_always]
              formula_type = formula[:type]
              formula_ref = formula[:ref]
              formula_si = formula[:si] || formula[:shared_index]
              xml_val = if formula.key?(:value)
                          formula[:value]
                        elsif formula.key?(:cached_value)
                          formula[:cached_value]
                        else
                          value
                        end
            else
              formula_expr = formula
              xml_val = value
            end
            formula_expr = formula_expr[1..] if formula_expr.is_a?(String) && formula_expr.start_with?("=")
            # The 0 written for a formula without a result is not to be taken for its result.
            formula_ca ||= xml_val.nil?
          end

          raise DslHelpers.unsupported_cell_value(xml_val, "#{col_ref}#{row_ref}") if xml_val.is_a?(Float) && !xml_val.finite?

          if formula_expr
            type, xml_val = resolve_formula_cached_value(xml_val)
          elsif !type
            case value
            when String
              if sst_index && (idx = shared_string_index(value, sst_index, sst))
                xml_val = idx
                type = "s"
              else
                type = "inlineStr"
              end
            when Xlsxrb::Elements::RichText
              if sst_index && (idx = shared_string_index(value, sst_index, sst))
                xml_val = idx
                type = "s"
              else
                type = "inlineStr"
                xml_val = value
              end
            when true
              xml_val = "1"
              type = "b"
            when false
              xml_val = "0"
              type = "b"
            when Time, DateTime
              xml_val = Xlsxrb::Ooxml::Utils.datetime_to_serial(value, date1904: @date1904)
            when Date
              xml_val = Xlsxrb::Ooxml::Utils.date_to_serial(value, date1904: @date1904)
            when TimeLike # after Date, so Date values skip TimeLike.===
              xml_val = Xlsxrb::Ooxml::Utils.datetime_to_serial(TimeLike.to_time(value), date1904: @date1904)
            when BigDecimal
              raise DslHelpers.unsupported_cell_value(value, "#{col_ref}#{row_ref}") unless value.finite?

              xml_val = decimal_text(value)
            when Xlsxrb::Elements::CellError
              xml_val = value.code
              type = "e"
            when Integer, Float, nil
              nil
            else
              raise DslHelpers.unsupported_cell_value(value, "#{col_ref}#{row_ref}")
            end
          end

          buf << '<c r="' << col_ref << row_ref << '"'
          buf << ' s="' << style_id.to_s << '"' if style_id
          buf << ' t="' << type << '"' if type

          if type == "inlineStr"
            if xml_val.is_a?(Xlsxrb::Elements::RichText)
              write_inline_rich_text(buf, xml_val)
            else
              write_inline_text(buf, xml_val.to_s)
            end
          elsif formula_expr || (formula_type && formula_type.to_sym == :shared && !formula_si.nil?)
            source = formula if formula.is_a?(Xlsxrb::Elements::Formula)
            buf << cell_metadata if source&.dynamic?
            f_attrs = formula_attributes(source, formula_type, formula_ref || (col_ref + row_ref if source&.dynamic?), formula_si, formula_ca)
            if formula_expr && !formula_expr.empty? && !(formula_type&.to_sym == :shared && formula_ref.nil?)
              buf << "><f#{f_attrs}>" << escape_formula(formula_expr) << "</f>"
            else
              buf << "><f#{f_attrs}/>"
            end
            if xml_val.nil?
              buf << "<v>0</v></c>"
            else
              v_str = xml_val.to_s
              v_str = if type == "str" || (type != "e" && xml_val.is_a?(String))
                        escape_text(v_str)
                      elsif xml_val.is_a?(Numeric)
                        v_str
                      else
                        escape_xml(v_str)
                      end
              buf << "<v>" << v_str << "</v></c>"
            end
          else
            v_str = xml_val.to_s
            v_str = if type == "str"
                      escape_text(v_str)
                    elsif xml_val.is_a?(Numeric) || xml_val.is_a?(BigDecimal)
                      v_str
                    else
                      escape_xml(v_str)
                    end
            buf << "><v>" << v_str << "</v></c>"
          end
        end

        buf << "</row>"
        if buf.bytesize >= 32_768
          @io.write(buf)
          buf.clear
        end

        unmapped.each { |node| @builder.write_unmapped(node) }
      end

      # Highly optimized row writing for StreamWriter that avoids allocating intermediate Hashes. Without
      # +shared_strings+, a SharedStringsWriter, the texts are written into the cells.
      def write_row_values(row_index, values, styles: nil, style_map: nil, shared_strings: nil, attrs: nil)
        start unless @started

        row_num = row_index + 1
        row_num_str = row_num < 65_536 ? INTEGER_STRINGS[row_num] : row_num.to_s
        buf = @row_buffer ||= String.new(capacity: 65_536)
        row_place = buf.bytesize
        known_formulas = @shared_formulas.size

        # The caller may change a String for the next row.
        styles = -styles if styles.is_a?(String)
        row_style = attrs ? attrs[:style_index] : nil
        row_style = -row_style if row_style.is_a?(String)
        max_len = values.length
        max_len = [max_len, styles.is_a?(Array) ? styles.length : (styles.keys.max || -1) + 1].max if styles.is_a?(Array) || styles.is_a?(Hash)
        same_styles = @last_cell_styles.equal?(styles) && @last_row_style.equal?(row_style) && @style_map.equal?(style_map)
        cell_styles = @last_styles if same_styles
        cell_styles = styles_of_row(styles, row_style, style_map, max_len) if cell_styles.nil? || cell_styles.size < max_len

        buf << '<row r="' << row_num_str << '"'
        if attrs
          row_style_id = resolve_style_id(row_style, style_map)
          buf << ' s="' << row_style_id.to_s << '" customFormat="1"' if row_style_id.is_a?(Integer)
          if attrs[:height]
            buf << ' ht="' << escape_xml(attrs[:height]) << (attrs[:custom_height] == false ? '"' : '" customHeight="1"')
          elsif attrs[:custom_height]
            buf << ' customHeight="1"'
          end
          buf << ' hidden="1"' if attrs[:hidden]
          buf << ' collapsed="1"' if attrs[:collapsed]
          buf << ' outlineLevel="' << escape_xml(attrs[:outline_level]) << '"' if attrs[:outline_level]
        end
        buf << ">"

        unstyled = styles.nil? && attrs.nil? && @column_styles.nil?
        write_cells(buf, values, max_len, row_index, row_num_str, cell_styles, unstyled, style_map, shared_strings)

        buf << "</row>"
        row_place = nil
        return unless buf.bytesize >= 32_768

        @io.write(buf)
        buf.clear
      ensure
        drop_row(row_place, known_formulas) if row_place
      end

      # Write the worksheet footer. Call once after all rows.
      # Options for post-sheetData elements (in OOXML order):
      def finish(drawing_rid: nil, picture_rid: nil, sheet_protection: nil, protected_ranges: nil, auto_filter: nil,
                 filter_columns: nil, sort_state: nil, merge_cells: nil,
                 conditional_formats: nil, data_validations: nil,
                 hyperlinks: nil, print_options: nil, page_margins: nil,
                 page_setup: nil, header_footer: nil, row_breaks: nil,
                 col_breaks: nil, column_breaks: nil, cell_watches: nil, ignored_errors: nil, tables: nil, table_start_rid: nil,
                 legacy_drawing_rid: nil, legacy_drawing_hf_rid: nil, sparkline_groups: nil, phonetic_pr: nil, sheet_calc_pr: nil, what_if: nil)
        return if @finished

        start unless @started
        @finished = true
        if @row_buffer && !@row_buffer.empty?
          @io.write(@row_buffer)
          @row_buffer.clear
        end
        @builder.close_tag("sheetData")

        # Elements must appear in OOXML specification order after sheetData
        sheet_protection = sheet_protection.to_h if sheet_protection.is_a?(Elements::MetadataRecord)
        print_options = print_options.to_h if print_options.is_a?(Elements::MetadataRecord)
        page_margins = page_margins.to_h if page_margins.is_a?(Elements::MetadataRecord)
        page_setup = page_setup.to_h if page_setup.is_a?(Elements::MetadataRecord)
        header_footer = header_footer.to_h if header_footer.is_a?(Elements::MetadataRecord)
        phonetic_pr = phonetic_pr.to_h if phonetic_pr.is_a?(Elements::MetadataRecord)
        sheet_calc_pr = sheet_calc_pr.to_h if sheet_calc_pr.is_a?(Elements::MetadataRecord)

        write_sheet_calc_pr(sheet_calc_pr) if sheet_calc_pr
        write_sheet_protection(sheet_protection) if sheet_protection
        write_protected_ranges(protected_ranges) if protected_ranges && !protected_ranges.empty?
        scenarios, consolidation = what_if.to_h.values_at(:scenarios, :data_consolidate)
        WorksheetWriter.write_scenarios(@builder, scenarios) if scenarios
        write_auto_filter(auto_filter, filter_columns, sort_state) if auto_filter || sort_state
        WorksheetWriter.write_data_consolidate(@builder, consolidation) if consolidation
        write_merge_cells(merge_cells) if merge_cells && !merge_cells.empty?
        write_phonetic_pr(phonetic_pr) if phonetic_pr
        write_conditional_formatting(conditional_formats) if conditional_formats && !conditional_formats.empty?
        write_data_validations(data_validations) if data_validations && !data_validations.empty?
        write_hyperlinks(hyperlinks) if hyperlinks && !hyperlinks.empty?
        write_print_options(print_options) if print_options && !print_options.empty?
        write_page_margins(page_margins) if page_margins
        write_page_setup(page_setup) if page_setup && !page_setup.empty?
        write_header_footer(header_footer) if header_footer && !header_footer.empty?
        write_row_breaks(row_breaks) if row_breaks && !row_breaks.empty?
        cbreaks = column_breaks || col_breaks
        write_col_breaks(cbreaks) if cbreaks && !cbreaks.empty?
        write_cell_watches(cell_watches) if cell_watches && !cell_watches.empty?
        write_ignored_errors(ignored_errors) if ignored_errors && !ignored_errors.empty?
        @builder.empty_tag("drawing", { "r:id": drawing_rid }) if drawing_rid
        @builder.empty_tag("legacyDrawing", { "r:id": legacy_drawing_rid }) if legacy_drawing_rid
        @builder.empty_tag("legacyDrawingHF", { "r:id": legacy_drawing_hf_rid }) if legacy_drawing_hf_rid
        @builder.empty_tag("picture", { "r:id": picture_rid }) if picture_rid
        write_table_parts(tables, table_start_rid) if tables && !tables.empty?
        write_sparklines(sparkline_groups) if sparkline_groups && !sparkline_groups.empty?
        @builder.close_tag("worksheet")
      end

      protected

      attr_reader :shared_formulas #: Hash[untyped, bool]
      attr_reader :shared_masters #: Hash[Integer, [FormulaTemplate, Integer, Integer, Array[Integer]]]

      private

      # Takes back a row that was not written to its end, because one of its cells could not be written.
      # The sheet then stays readable when the caller goes on after the error.
      #: (Integer place, Integer known_formulas) -> void
      def drop_row(place, known_formulas)
        @row_buffer = @row_buffer&.byteslice(0, place)
        ExcelInput.forget_formulas(@shared_formulas, known_formulas)
      end

      # Appends the cell of an Integer. +open+ is the start of the cell up to its column, and +start+ is what
      # stands between the reference and the value.
      #: (String buf, String open, String row_num_str, String start, Integer value) -> void
      def append_integer_cell(buf, open, row_num_str, start, value)
        if value >= 0 && value < 65_536
          buf.append_as_bytes(open, row_num_str, start, INTEGER_STRINGS[value], "</v></c>")
        elsif value.positive? && value < 655_360_000
          # Two Strings that are there already take less time than a new one.
          buf.append_as_bytes(open, row_num_str, start, INTEGER_STRINGS[value / 10_000], LAST_DIGITS[value % 10_000], "</v></c>")
        else
          val_str = value < 1_000_000_000_000_000_000 && value > -1_000_000_000_000_000_000 ? value.to_s : large_integer_text(value)
          buf.append_as_bytes(open, row_num_str, start, val_str, "</v></c>")
        end
      end

      # Appends the cell of a Float with the text that Float#to_s gives for it. A number of at most four
      # decimals and 15 digits is written from an Integer, which takes less time than Float#to_s: no other
      # decimal of 15 digits is the same Float, so its shortest text is that decimal. The other arguments are
      # those of {#append_integer_cell}.
      #: (String buf, String open, String row_num_str, String start, Float value) -> void
      def append_float_cell(buf, open, row_num_str, start, value)
        raise DslHelpers.unsupported_cell_value(value, "#{open.delete_prefix('<c r="')}#{row_num_str}") unless value.finite?

        sign = value.negative? ? "-" : ""
        size = value.abs
        scaled = size * 10_000.0
        if scaled < 1.0e15
          ten_thousandths = (scaled + 0.5).to_i
          # 0.0 goes the other way, as -0.0 has a sign that negative? does not tell.
          if ten_thousandths != 0 && (size - (ten_thousandths / 10_000.0)).zero?
            whole = ten_thousandths / 10_000
            fraction = FRACTION_ENDS[ten_thousandths % 10_000]
            if whole < 65_536
              buf.append_as_bytes(open, row_num_str, start, sign, INTEGER_STRINGS[whole], fraction)
            elsif whole < 655_360_000
              buf.append_as_bytes(open, row_num_str, start, sign, INTEGER_STRINGS[whole / 10_000], LAST_DIGITS[whole % 10_000], fraction)
            else
              buf.append_as_bytes(open, row_num_str, start, sign, whole.to_s, fraction)
            end
            return
          end
        end
        val_str = value.to_s
        buf.append_as_bytes(open, row_num_str, start, val_str, "</v></c>")
      end

      # Writes the cells of a row. A cell is appended in one call, which copies its parts without a look at
      # their encodings: all of them are ASCII. The loop is not in write_row_values, where the ensure clause
      # makes Ruby allocate an object for each +next+.
      #: (String buf, untyped values, Integer max_len, Integer row_index, String row_num_str, Array[CellStyle] cell_styles, bool unstyled, untyped style_map, SharedStringsWriter? shared_strings) -> void
      def write_cells(buf, values, max_len, row_index, row_num_str, cell_styles, unstyled, style_map, shared_strings)
        shared_texts = shared_strings&.texts
        plain_formulas = nil
        col_index = 0
        while col_index < max_len
          # Indexing past the end of values yields nil.
          value = values[col_index]
          style = cell_styles[col_index]
          open = CELL_OPENS[col_index] || %(<c r="#{column_letter(col_index)})

          case value
          when nil
            empty_end = style.empty_end
            buf.append_as_bytes(open, row_num_str, empty_end) if empty_end
          when String
            DslHelpers.check_cell_text_length!(value) if @strict_excel_mode && value.bytesize > DslHelpers::MAX_CELL_TEXT_LENGTH

            if shared_texts
              idx = shared_texts[value] || shared_text_index(value, shared_strings)
              buf.append_as_bytes(open, row_num_str, style.text_start, INTEGER_STRINGS[idx] || idx.to_s, "</v></c>")
            else
              buf.append_as_bytes(open, row_num_str, style.attribute, '" t="inlineStr"')
              write_inline_text(buf, value)
            end
          when Integer
            append_integer_cell(buf, open, row_num_str, style.number_start, value)
          when Float
            append_float_cell(buf, open, row_num_str, style.number_start, value)
          when true
            buf.append_as_bytes(open, row_num_str, style.attribute, '" t="b"><v>1</v></c>')
          when false
            buf.append_as_bytes(open, row_num_str, style.attribute, '" t="b"><v>0</v></c>')
          when Time, DateTime
            start = style.time_start ||= CellStyle.number_start(date_style_id(value, style, style_map))
            append_float_cell(buf, open, row_num_str, start, Xlsxrb::Ooxml::Utils.datetime_to_serial(value, date1904: @date1904))
          when Date
            start = style.date_start ||= CellStyle.number_start(date_style_id(value, style, style_map))
            append_integer_cell(buf, open, row_num_str, start, Xlsxrb::Ooxml::Utils.date_to_serial(value, date1904: @date1904))
          when Symbol
            buf.append_as_bytes(open, row_num_str, style.attribute, '"')
            append_symbol(buf, value, shared_strings)
          when TimeLike # after Date, so Date values skip TimeLike.===
            start = style.time_like_start ||= CellStyle.number_start(date_style_id(value, style, style_map))
            append_float_cell(buf, open, row_num_str, start, Xlsxrb::Ooxml::Utils.datetime_to_serial(TimeLike.to_time(value), date1904: @date1904))
          when Elements::Formula
            plain_formulas = unstyled && !(@date_style_resolver && date_results?(values)) if plain_formulas.nil?
            if plain_formulas
              write_plain_formula(buf, open.delete_prefix('<c r="'), row_num_str, value)
            else
              style_id = @date_style_resolver && date_result?(value) ? date_style_id(value.cached_value, style, style_map, result: true) : style.id
              write_complex_cell(buf, open.delete_prefix('<c r="'), row_num_str, value, style_id, shared_strings)
            end
          else
            write_complex_cell(buf, open.delete_prefix('<c r="'), row_num_str, value, style.id, shared_strings)
          end
          col_index += 1
        end
      rescue ArgumentError => e
        raise DslHelpers.error_in_cell(e, row_index, col_index)
      end

      # Returns the style id of a cell with a date or a time, which has a default one where the cell has no style.
      # +result+ is true for the result of a formula.
      #: (untyped value, CellStyle style, untyped style_map, ?result: bool) -> Integer?
      def date_style_id(value, style, style_map, result: false)
        style_id = style.id
        style_id = @date_style_resolver.call(value, style_id, style.name, style.column_index, result) if @date_style_resolver
        return style_id if style_id.is_a?(Integer)

        default = style_map && style_map[value.is_a?(Date) && !value.is_a?(DateTime) ? "__xlsxrb_date" : "__xlsxrb_time"]
        default if default.is_a?(Integer)
      end

      # Returns whether one of the values of a row is a formula with a date or a time as its result.
      #: (untyped values) -> bool
      def date_results?(values)
        values.length.times.any? { |index| (value = values[index]).is_a?(Elements::Formula) && date_result?(value) }
      end

      #: (Elements::Formula formula) -> bool
      def date_result?(formula)
        result = formula.cached_value
        result.is_a?(Date) || result.is_a?(Time)
      end

      # Returns the styles of the cells of a row, one for each of at least +size+ columns. The styles of rows with
      # the same cell styles and the same row style are kept until forget_style_ids. Cell styles are known by the
      # object they are, so only those in a frozen Array are kept: StreamWriter gives the same one for the same styles.
      #: (untyped cell_styles, untyped row_style, untyped style_map, Integer size) -> Array[CellStyle]
      def styles_of_row(cell_styles, row_style, style_map, size)
        forget_style_ids unless @style_map.equal?(style_map)
        @style_map = style_map
        collection = cell_styles.is_a?(Array) || cell_styles.is_a?(Hash)
        return styles_of_cells(cell_styles, row_style, style_map, size) if collection && !cell_styles.frozen?

        if cell_styles.nil?
          styles = inherited_styles(row_style, style_map, size)
        else
          styles = @row_styles[row_style]&.[](cell_styles)
          if styles.nil? || styles.size < size
            if collection
              styles = styles_of_cells(cell_styles, row_style, style_map, size)
            else
              own = own_style(cell_styles, style_map)
              styles = own ? Array.new(size, own) : inherited_styles(row_style, style_map, size)
            end
            limit_row_styles(size)
            (@row_styles[row_style] ||= {}.compare_by_identity)[cell_styles] = styles
          end
        end
        @last_cell_styles = cell_styles
        @last_row_style = row_style
        @last_styles = styles
      end

      # Returns the styles of cells that are given one for each column.
      #: (untyped cell_styles, untyped row_style, untyped style_map, Integer size) -> Array[CellStyle]
      def styles_of_cells(cell_styles, row_style, style_map, size)
        styles = inherited_styles(row_style, style_map, size).dup
        own_styles = @own_styles
        col_index = 0
        while col_index < size
          name = cell_styles[col_index]
          unless name.nil?
            style = own_styles[name] || own_style(name, style_map)
            styles[col_index] = style if style
          end
          col_index += 1
        end
        styles
      end

      # Returns the style that is given for a cell itself, or false for a name that is not known.
      #: (untyped name, untyped style_map) -> (CellStyle | false)
      def own_style(name, style_map)
        known = @own_styles[name]
        return known unless known.nil?

        name = -name if name.is_a?(String)
        style_id = resolve_style_id(name, style_map)
        @own_styles[name] = style_id ? CellStyle.new(style_id, name: name, own: true) : false
      end

      # Returns the styles that the cells of a row have without one of their own: that of the row, or those of
      # the columns.
      #: (untyped row_style, untyped style_map, Integer size) -> Array[CellStyle]
      def inherited_styles(row_style, style_map, size)
        styles = @inherited_styles[row_style]
        return styles if styles && styles.size >= size

        # A row longer than those before may be followed by one that is longer still.
        size = [size, styles.size * 2].max if styles
        row_style_id = resolve_style_id(row_style, style_map)
        styles = Array.new(size, CellStyle.new(row_style_id, name: row_style))
        unless row_style_id
          @column_styles&.each do |col_index, column_style|
            next if col_index >= size

            style_id = resolve_style_id(column_style, style_map)
            styles[col_index] = CellStyle.new(style_id, column_index: col_index) if style_id
          end
        end
        limit_row_styles(size)
        @inherited_styles[row_style] = styles
      end

      # Counts the styles of a row that is about to be kept, and drops the rows before when they are too many.
      #: (Integer size) -> void
      def limit_row_styles(size)
        return if (@row_styles_size += size) <= ROW_STYLES_LIMIT

        @row_styles.clear
        @inherited_styles.clear
        @row_styles_size = size
      end

      # Writes the cell of a formula in a row without styles.
      #: (String buf, String col_ref, String row_num_str, Elements::Formula value) -> void
      def write_plain_formula(buf, col_ref, row_num_str, value)
        ExcelInput.check_formula(value, @shared_formulas, value.type && Elements::Cell._parse_ref("#{col_ref}#{row_num_str}")) if @strict_excel_mode
        value = placed_formula(value, "#{col_ref}#{row_num_str}") if value.type
        raise DslHelpers.unsupported_cell_value(value.cached_value, "#{col_ref}#{row_num_str}") if value.cached_value.is_a?(Float) && !value.cached_value.finite?

        formula_expr = value.expression || ""
        formula_expr = formula_expr[1..] if formula_expr.start_with?("=")
        dynamic = value.dynamic?
        f_attrs = formula_attributes(value, value.type, value.ref || ("#{col_ref}#{row_num_str}" if dynamic), value.shared_index, value.calculate_always? || value.cached_value.nil?)
        c_type_sym, resolved_v = resolve_formula_cached_value(value.cached_value)
        c_type = FORMULA_C_TYPE_ATTRS[c_type_sym] || ""
        v_val = if resolved_v.nil?
                  0
                elsif c_type_sym == "e"
                  escape_xml(resolved_v)
                elsif resolved_v.is_a?(Numeric)
                  resolved_v
                else
                  escape_text(resolved_v)
                end
        f_tag = if formula_expr && !formula_expr.empty? && !(value.type&.to_sym == :shared && value.ref.nil?)
                  "<f#{f_attrs}>#{escape_formula(formula_expr)}</f>"
                else
                  "<f#{f_attrs}/>"
                end
        buf << "<c r=\"#{col_ref}#{row_num_str}\"#{c_type}#{cell_metadata if dynamic}>#{f_tag}<v>#{v_val}</v></c>"
      end

      # Returns the attribute of a cell whose formula spills, and notes that one is written.
      #: () -> String
      def cell_metadata
        @dynamic_formulas = true
        CELL_METADATA
      end

      # Returns the formula to write in the cell +ref+. A cell of a shared formula has only the index of
      # the formula in the file, and its text follows from the cell that gives the range, also when the
      # text of that cell is given again. Where that cell is gone, or the cell has another text, the
      # cell gets a formula of its own. So does a cell outside
      # of its own range, or with an index that is given before: Excel does not open a file with these.
      #: (Elements::Formula formula, String ref) -> Elements::Formula
      def placed_formula(formula, ref)
        return formula unless formula.type&.to_sym == :shared && !formula.expression.to_s.empty?

        row, column = Elements::Cell._parse_ref(ref)
        master, master_row, master_column, bounds = @shared_masters[formula.shared_index]
        bounds = DslHelpers.parse_merge_bounds(formula.ref) if formula.ref
        return formula if formula.ref && !bounds # The checks of the sheet report a ref that is no range.

        if bounds && row.between?(bounds[0], bounds[2]) && column.between?(bounds[1], bounds[3])
          if !formula.ref
            text = formula.expression.delete_prefix("=")
            return formula if [master.shift(row - master_row, column - master_column), master.shift(0, 0)].include?(text)
          elsif !master
            @shared_masters[formula.shared_index] = [FormulaTemplate.new(formula.expression.delete_prefix("=")), row, column, bounds]
            return formula
          end
        end
        formula.with(type: nil, ref: nil, shared_index: nil)
      end

      # Returns the attributes of the <f> element of a formula, each with a space before it. +formula+ is nil
      # for a formula given as a Hash or a String.
      #: (Elements::Formula? formula, (Symbol | String)? type, untyped ref, untyped shared_index, untyped always) -> String
      def formula_attributes(formula, type, ref, shared_index, always)
        attrs = +""
        case type&.to_sym
        when :array
          attrs << ' t="array"'
          attrs << ' aca="1"' if formula&.always_calculate_array?
          attrs << %( ref="#{escape_xml(ref)}") if ref
        when :shared
          attrs << ' t="shared"'
          attrs << %( si="#{escape_xml(shared_index)}") if shared_index
          attrs << %( ref="#{escape_xml(ref)}") if ref
        when :data_table
          attrs << ' t="dataTable"'
          attrs << %( ref="#{escape_xml(ref)}") if ref
          attrs << ' dt2D="1"' if formula&.data_table_2d?
          attrs << ' dtr="1"' if formula&.data_table_row?
          attrs << %( r1="#{escape_xml(formula.data_table_ref1)}") if formula&.data_table_ref1
          attrs << %( r2="#{escape_xml(formula.data_table_ref2)}") if formula&.data_table_ref2
        end
        attrs << ' ca="1"' if always
        attrs << ' bx="1"' if formula&.assign_to_name?
        attrs
      end

      # Writes the text of a Symbol that is given for the value of a cell (ADR 0069), after the start of the cell.
      #: (String buf, Symbol value, untyped shared_strings) -> void
      def append_symbol(buf, value, shared_strings)
        text = value.name
        DslHelpers.check_cell_text_length!(text) if @strict_excel_mode && text.bytesize > DslHelpers::MAX_CELL_TEXT_LENGTH
        if shared_strings
          buf << ' t="s"><v>' << (shared_strings.texts[text] || shared_text_index(text, shared_strings)).to_s << "</v></c>"
        else
          write_inline_text(buf << ' t="inlineStr"', text)
        end
      end

      # Writes a cell for write_cells whose value is a formula, rich text, BigDecimal,
      # cell error, or another value that write_cells does not write itself.
      def write_complex_cell(buf, col_ref, row_num_str, value, style_id, shared_strings)
        formula_expr = nil
        formula_ca = false
        formula_type = nil
        formula_ref = nil
        formula_si = nil
        xml_val = value
        type = nil

        case value
        when Xlsxrb::Elements::Formula
          ExcelInput.check_formula(value, @shared_formulas, value.type && Elements::Cell._parse_ref("#{col_ref}#{row_num_str}")) if @strict_excel_mode
          value = placed_formula(value, "#{col_ref}#{row_num_str}") if value.type
          formula_expr = value.expression
          # The 0 written for a formula without a result is not to be taken for its result.
          formula_ca = value.calculate_always? || value.cached_value.nil?
          formula_type = value.type
          formula_ref = value.ref
          formula_si = value.shared_index
          type, xml_val = resolve_formula_cached_value(value.cached_value)
        when Xlsxrb::Elements::RichText
          ExcelInput.check_rich_text(value, "#{col_ref}#{row_num_str}") if @strict_excel_mode
          if shared_strings
            xml_val = shared_rich_text_index(value, shared_strings)
            type = "s"
          else
            xml_val = value
            type = "inlineStr"
          end
        when BigDecimal
          raise DslHelpers.unsupported_cell_value(value, "#{col_ref}#{row_num_str}") unless value.finite?

          xml_val = decimal_text(value)
        when Xlsxrb::Elements::CellError
          xml_val = value.code
          type = "e"
        else
          raise DslHelpers.unsupported_cell_value(value, "#{col_ref}#{row_num_str}")
        end

        raise DslHelpers.unsupported_cell_value(xml_val, "#{col_ref}#{row_num_str}") if xml_val.is_a?(Float) && !xml_val.finite?

        formula_expr = formula_expr[1..] if formula_expr&.start_with?("=")

        buf << '<c r="' << col_ref << row_num_str << '"'
        buf << ' s="' << style_id.to_s << '"' if style_id
        buf << ' t="' << type << '"' if type
        if formula_expr || (formula_type && formula_type.to_sym == :shared && !formula_si.nil?)
          buf << cell_metadata if value.dynamic?
          f_attrs = formula_attributes(value, formula_type, formula_ref || ("#{col_ref}#{row_num_str}" if value.dynamic?), formula_si, formula_ca)
          if formula_expr && !formula_expr.empty? && !(formula_type&.to_sym == :shared && formula_ref.nil?)
            buf << "><f#{f_attrs}>" << escape_formula(formula_expr) << "</f>"
          else
            buf << "><f#{f_attrs}/>"
          end
          if xml_val.nil?
            buf << "<v>0</v></c>"
          else
            v_str = xml_val.to_s
            v_str = if type == "str" || (type != "e" && xml_val.is_a?(String))
                      escape_text(v_str)
                    elsif xml_val.is_a?(Numeric)
                      v_str
                    else
                      escape_xml(v_str)
                    end
            buf << "<v>" << v_str << "</v></c>"
          end
        elsif type == "inlineStr"
          if xml_val.is_a?(Xlsxrb::Elements::RichText)
            write_inline_rich_text(buf, xml_val)
          else
            write_inline_text(buf, xml_val.to_s)
          end
        else
          v_str = xml_val.to_s
          v_str = escape_xml(v_str) unless xml_val.is_a?(Numeric) || xml_val.is_a?(BigDecimal)
          buf << "><v>" << v_str << "</v></c>"
        end
      end

      # Returns the index of a text in the shared strings, adding it when it is not there yet.
      # Every cell of a sheet can have the same long text, and a Hash reads a text to its end for each
      # lookup, so a long one is known by the object it is after the first time.
      def shared_string_index(value, sst_index, sst)
        long_texts = (@long_texts ||= {}.compare_by_identity) unless value.is_a?(String) && value.bytesize < 1024
        known = long_texts[value] if long_texts
        return known if known

        index = sst_index[value] || (sst && (sst_index[value] = sst.push(value).size - 1))
        long_texts[value] = index if long_texts && index
        index
      end

      # Returns the place in the shared strings of a stream of a text that is not among those it holds.
      #: (String value, SharedStringsWriter shared_strings) -> Integer
      def shared_text_index(value, shared_strings)
        shared_strings.index(value) do |buf|
          DslHelpers.check_cell_text_encoding!(value) unless value.ascii_only?
          text = escape_text(value)
          buf << (XmlBuilder.outer_space?(text) ? '<si><t xml:space="preserve">' : "<si><t>") << text << "</t></si>"
        end
      end

      # Returns the place of the rich text of a cell in the shared strings of a stream.
      #: (Elements::RichText value, SharedStringsWriter shared_strings) -> Integer
      def shared_rich_text_index(value, shared_strings)
        known = shared_strings.place_of_rich_text(value)
        return known if known

        xml = +"<si>"
        write_rich_text_runs(xml, value)
        xml << "</si>"
        shared_strings.index(xml, value) { |buf| buf << xml }
      end

      # Returns the text of a whole number of a cell that has 19 digits or more. The row loops write a shorter
      # one themselves, and compare it with literals: a call or a constant there is slower with YJIT.
      #: (Integer value) -> String
      def large_integer_text(value)
        ExcelInput.check_number(value) if @strict_excel_mode
        DslHelpers.number_text(value)
      end

      # Returns the text of a BigDecimal of a cell.
      #: (BigDecimal value) -> String
      def decimal_text(value)
        ExcelInput.check_number(value) if @strict_excel_mode
        DslHelpers.number_text(value)
      end

      def resolve_style_id(style, style_map)
        return nil if style.nil?
        # Without names to look up, an index is the style id.
        return style if style_map.nil? && style.is_a?(Integer)

        if style_map
          mapped = style_map[style.is_a?(Symbol) ? style.name : style.to_s]
          # A style id is written into an attribute as it is, so only an Integer is one.
          return mapped if mapped.is_a?(Integer)
        end

        return 0 if [:default, :none, "default", "none"].include?(style)

        style.is_a?(Integer) ? style : nil
      end

      # --- Pre-sheetData elements ---

      def write_sheet_properties(props)
        props = props.to_h if props.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:syncHorizontal] = props[:sync_horizontal] ? "1" : "0" unless props[:sync_horizontal].nil?
        attrs[:syncVertical] = props[:sync_vertical] ? "1" : "0" unless props[:sync_vertical].nil?
        attrs[:syncRef] = props[:sync_ref].to_s unless props[:sync_ref].to_s.empty?
        attrs[:transitionEvaluation] = props[:transition_evaluation] ? "1" : "0" unless props[:transition_evaluation].nil?
        attrs[:transitionEntry] = props[:transition_entry] ? "1" : "0" unless props[:transition_entry].nil?
        attrs[:published] = props[:published] ? "1" : "0" unless props[:published].nil?
        attrs[:codeName] = props[:code_name].to_s unless props[:code_name].to_s.empty?
        attrs[:filterMode] = props[:filter_mode] ? "1" : "0" unless props[:filter_mode].nil?
        attrs[:enableFormatConditionsCalculation] = props[:enable_format_conditions_calculation] ? "1" : "0" unless props[:enable_format_conditions_calculation].nil?
        tc_attrs = build_tab_color_attrs(props)

        apply_styles, summary_below, summary_right, show_outline_symbols = props.values_at(:apply_styles, :summary_below, :summary_right, :show_outline_symbols)
        has_outline = !apply_styles.nil? || !summary_below.nil? || !summary_right.nil? || !show_outline_symbols.nil?

        fit_to_page = props[:fit_to_page]
        auto_page_breaks = props[:auto_page_breaks]

        has_children = tc_attrs || !fit_to_page.nil? || !auto_page_breaks.nil? || has_outline
        if has_children
          @builder.open_tag("sheetPr", attrs)
          @builder.empty_tag("tabColor", tc_attrs) if tc_attrs

          if has_outline
            outline_attrs = {}
            outline_attrs[:applyStyles] = apply_styles ? "1" : "0" unless apply_styles.nil?
            outline_attrs[:summaryBelow] = summary_below ? "1" : "0" unless summary_below.nil?
            outline_attrs[:summaryRight] = summary_right ? "1" : "0" unless summary_right.nil?
            outline_attrs[:showOutlineSymbols] = show_outline_symbols ? "1" : "0" unless show_outline_symbols.nil?
            @builder.empty_tag("outlinePr", outline_attrs) unless outline_attrs.empty?
          end

          psp_attrs = {}
          psp_attrs[:autoPageBreaks] = auto_page_breaks ? "1" : "0" unless auto_page_breaks.nil?
          psp_attrs[:fitToPage] = fit_to_page ? "1" : "0" unless fit_to_page.nil?
          @builder.empty_tag("pageSetUpPr", psp_attrs) unless psp_attrs.empty?

          @builder.close_tag("sheetPr")
        else
          @builder.empty_tag("sheetPr", attrs) unless attrs.empty?
        end
      end

      def build_tab_color_attrs(props)
        tc = props[:tab_color]
        if tc.is_a?(Elements::Color) || tc.is_a?(Hash)
          attrs = Utils.color_attributes(tc)
          attrs.empty? ? nil : attrs
        elsif tc.is_a?(String) || tc.is_a?(Symbol)
          { rgb: tab_color_rgb(tc) }
        elsif props[:tab_color_theme]
          attrs = { theme: props[:tab_color_theme].to_s }
          attrs[:tint] = props[:tab_color_tint].to_s if props[:tab_color_tint]
          attrs
        elsif props[:tab_color_indexed]
          { indexed: props[:tab_color_indexed].to_s }
        elsif props[:tab_color_auto]
          { auto: "1" }
        end
      end

      # Writes a hex tab color as given (without "#") and resolves a color name such as :red to
      # aRGB hex, as for cell styles.
      def tab_color_rgb(color)
        hex = color.to_s.delete_prefix("#")
        return hex if hex.match?(/\A(\h{6}|\h{8})\z/)

        rgb = StyleBuilder.resolve_color(color.is_a?(Symbol) ? color : color.to_s.to_sym).to_s
        raise ArgumentError, "unknown tab color: #{color.inspect}" unless rgb.match?(/\A\h{8}\z/)

        rgb
      end

      def write_sheet_views(freeze_pane: nil, split_pane: nil, selection: nil, sheet_view: nil)
        @builder.open_tag("sheetViews")
        sv_attrs = { workbookViewId: "0" }
        if sheet_view
          sv_attrs[:windowProtection] = sheet_view[:window_protection] ? "1" : "0" unless sheet_view[:window_protection].nil?
          sv_attrs[:showFormulas] = sheet_view[:show_formulas] ? "1" : "0" unless sheet_view[:show_formulas].nil?
          sv_attrs[:showGridLines] = sheet_view[:show_grid_lines] ? "1" : "0" unless sheet_view[:show_grid_lines].nil?
          sv_attrs[:showRowColHeaders] = sheet_view[:show_row_column_headers] ? "1" : "0" unless sheet_view[:show_row_column_headers].nil?
          sv_attrs[:showZeros] = sheet_view[:show_zeros] ? "1" : "0" unless sheet_view[:show_zeros].nil?
          sv_attrs[:rightToLeft] = sheet_view[:right_to_left] ? "1" : "0" unless sheet_view[:right_to_left].nil?
          sv_attrs[:tabSelected] = "1" if sheet_view[:tab_selected]
          sv_attrs[:showRuler] = sheet_view[:show_ruler] ? "1" : "0" unless sheet_view[:show_ruler].nil?
          sv_attrs[:showOutlineSymbols] = sheet_view[:show_outline_symbols] ? "1" : "0" unless sheet_view[:show_outline_symbols].nil?
          sv_attrs[:defaultGridColor] = sheet_view[:default_grid_color] ? "1" : "0" unless sheet_view[:default_grid_color].nil?
          sv_attrs[:showWhiteSpace] = sheet_view[:show_white_space] ? "1" : "0" unless sheet_view[:show_white_space].nil?
          sv_attrs[:view] = Elements::Enums.to_xml(:sheet_view_type, sheet_view[:view]) if sheet_view[:view]
          sv_attrs[:topLeftCell] = sheet_view[:top_left_cell].to_s if sheet_view[:top_left_cell]
          sv_attrs[:colorId] = sheet_view[:color_id].to_s if sheet_view[:color_id]
          %i[zoom_scale zoom_scale_normal zoom_scale_sheet_layout_view zoom_scale_page_layout_view].each do |key|
            z = Utils.valid_zoom_scale(sheet_view[key])
            sv_attrs[Utils.camelize(key).to_sym] = z.to_s if z
          end
        end
        @builder.open_tag("sheetView", sv_attrs)
        if freeze_pane
          pane_attrs = {}
          col_val = freeze_pane[:column] || freeze_pane[:col]
          row_val = freeze_pane[:row]
          pane_attrs[:xSplit] = col_val.to_s if col_val&.positive?
          pane_attrs[:ySplit] = row_val.to_s if row_val&.positive?
          top_left_col = column_letter(col_val || 0)
          top_left_row = (row_val || 0) + 1
          pane_attrs[:topLeftCell] = freeze_pane[:top_left_cell] || "#{top_left_col}#{top_left_row}"
          pane_attrs[:state] = freeze_pane[:state] == :frozen_split ? "frozenSplit" : "frozen"
          # Determine active pane
          active_pane_fallback = if (col_val || 0).positive? && (row_val || 0).positive?
                                   "bottomRight"
                                 elsif (col_val || 0).positive?
                                   "topRight"
                                 else
                                   "bottomLeft"
                                 end
          pane_attrs[:activePane] = Elements::Enums.to_xml(:pane, freeze_pane[:active_pane]) || active_pane_fallback
          @builder.empty_tag("pane", pane_attrs)
        elsif split_pane
          pane_attrs = {}
          pane_attrs[:xSplit] = Utils.split_twips(split_pane[:x_split]) if split_pane[:x_split]&.positive?
          pane_attrs[:ySplit] = Utils.split_twips(split_pane[:y_split]) if split_pane[:y_split]&.positive?
          pane_attrs[:topLeftCell] = split_pane[:top_left_cell] if split_pane[:top_left_cell]
          pane_attrs[:activePane] = Elements::Enums.to_xml(:pane, split_pane[:active_pane]) if split_pane[:active_pane]
          pane_attrs[:state] = Elements::Enums.to_xml(:pane_state, split_pane[:state]) if split_pane[:state]
          @builder.empty_tag("pane", pane_attrs)
        end
        active_selection = selection || (sheet_view[:selection] if sheet_view)
        if active_selection
          selections = active_selection.is_a?(Array) ? active_selection : [active_selection]
          selections.each do |sel|
            sel_attrs = {}
            sel_attrs[:pane] = Elements::Enums.to_xml(:pane, sel[:pane]) if sel[:pane]
            sel_attrs[:activeCell] = sel[:active_cell].to_s if sel[:active_cell]
            sel_attrs[:activeCellId] = sel[:active_cell_id].to_s if sel[:active_cell_id]
            sqref = sel[:sqref] || sel[:active_cell]
            sel_attrs[:sqref] = sqref.to_s if sqref
            @builder.empty_tag("selection", sel_attrs) unless sel_attrs.empty?
          end
        end
        sheet_view[:pivot_selections].each { |ps| Writer::FeaturesXml.write_pivot_selection_xml(@builder, ps) } if sheet_view && sheet_view[:pivot_selections]&.any?
        @builder.close_tag("sheetView")
        @builder.close_tag("sheetViews")
      end

      def write_sheet_format_pr(fmt)
        fmt = fmt.to_h if fmt.is_a?(Elements::MetadataRecord)
        return if fmt.nil? || fmt.empty?

        attrs = {}
        attrs[:defaultRowHeight] = fmt[:default_row_height].to_s if fmt[:default_row_height]
        dcw = fmt[:default_column_width] || fmt[:default_col_width]
        attrs[:defaultColWidth] = dcw.to_s if dcw
        bcw = fmt[:base_column_width] || fmt[:base_col_width]
        attrs[:baseColWidth] = bcw.to_s if bcw
        attrs[:outlineLevelRow] = fmt[:outline_level_row].to_s if fmt[:outline_level_row]
        olc = fmt[:outline_level_column] || fmt[:outline_level_col]
        attrs[:outlineLevelCol] = olc.to_s if olc
        attrs[:customHeight] = "1" if fmt[:custom_height]
        attrs[:zeroHeight] = "1" if fmt[:zero_height]
        attrs[:thickTop] = "1" if fmt[:thick_top]
        attrs[:thickBottom] = "1" if fmt[:thick_bottom]
        # The schema asks for the height, and Excel does not open a file without it.
        @builder.empty_tag("sheetFormatPr", { defaultRowHeight: "15", **attrs }) unless attrs.empty?
      end

      # --- Post-sheetData elements (in OOXML order) ---

      def write_sheet_protection(opts)
        opts = opts.to_h if opts.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:sheet] = "1" if opts[:sheet] != false
        attrs[:objects] = "1" if opts[:allow_objects] == false
        attrs[:scenarios] = "1" if opts[:allow_scenarios] == false
        attrs[:formatCells] = "0" if opts[:allow_format_cells]
        attrs[:formatColumns] = "0" if opts[:allow_format_columns]
        attrs[:formatRows] = "0" if opts[:allow_format_rows]
        attrs[:insertColumns] = "0" if opts[:allow_insert_columns]
        attrs[:insertRows] = "0" if opts[:allow_insert_rows]
        attrs[:insertHyperlinks] = "0" if opts[:allow_insert_hyperlinks]
        attrs[:deleteColumns] = "0" if opts[:allow_delete_columns]
        attrs[:deleteRows] = "0" if opts[:allow_delete_rows]
        attrs[:selectLockedCells] = "1" if opts[:allow_select_locked_cells] == false
        attrs[:sort] = "0" if opts[:allow_sort]
        attrs[:autoFilter] = "0" if opts[:allow_auto_filter]
        attrs[:pivotTables] = "0" if opts[:allow_pivot_tables]
        attrs[:selectUnlockedCells] = "1" if opts[:allow_select_unlocked_cells] == false
        legacy_pw = opts[:legacy_password_hash] || opts[:password]
        attrs[:password] = legacy_pw if legacy_pw
        attrs[:algorithmName] = opts[:algorithm_name] if opts[:algorithm_name]
        attrs[:hashValue] = opts[:hash_value] if opts[:hash_value]
        attrs[:saltValue] = opts[:salt_value] if opts[:salt_value]
        attrs[:spinCount] = opts[:spin_count].to_s if opts[:spin_count]
        # A protection that is off and says no more is none.
        @builder.empty_tag("sheetProtection", attrs) unless attrs.empty?
      end

      def write_protected_ranges(ranges)
        @builder.open_tag("protectedRanges")
        ranges.each do |pr|
          attrs = { sqref: pr[:sqref].to_s, name: pr[:name].to_s }
          legacy_pw = pr[:legacy_password_hash] || pr[:password]
          attrs[:password] = legacy_pw.to_s if legacy_pw
          attrs[:algorithmName] = pr[:algorithm_name].to_s if pr[:algorithm_name]
          attrs[:hashValue] = pr[:hash_value].to_s if pr[:hash_value]
          attrs[:saltValue] = pr[:salt_value].to_s if pr[:salt_value]
          attrs[:spinCount] = pr[:spin_count].to_s if pr[:spin_count]
          attrs[:securityDescriptor] = pr[:security_descriptor].to_s if pr[:security_descriptor]
          sds = Array(pr[:security_descriptors])
          if sds.empty?
            @builder.empty_tag("protectedRange", attrs)
          else
            @builder.open_tag("protectedRange", attrs)
            sds.each { |sd| @builder.tag("securityDescriptor") { @builder.text(sd.to_s) } }
            @builder.close_tag("protectedRange")
          end
        end
        @builder.close_tag("protectedRanges")
      end

      # Writes autoFilter with its filter columns and sort state. Without a range there is
      # no autoFilter, and the sort state is written as a child of the worksheet, where the
      # schema has it after autoFilter.
      def write_auto_filter(range, filter_columns, sort_state)
        filter_columns = nil unless range
        if (filter_columns && !filter_columns.empty?) || sort_state
          @builder.open_tag("autoFilter", { ref: range }) if range
          filter_columns&.each do |col_id, filter|
            WorksheetWriter.write_filter_column(@builder, col_id, filter)
          end
          WorksheetWriter.write_sort_state(@builder, sort_state) if sort_state
          @builder.close_tag("autoFilter") if range
        else
          @builder.empty_tag("autoFilter", { ref: range })
        end
      end

      def write_merge_cells(ranges)
        @builder.open_tag("mergeCells", { count: ranges.size.to_s })
        ranges.each do |range|
          @builder.empty_tag("mergeCell", { ref: range })
        end
        @builder.close_tag("mergeCells")
      end

      def write_conditional_formatting(rules)
        rules = rules.map { |r| r.is_a?(Elements::MetadataRecord) ? r.to_h : r }
        # A rule without a priority takes its position among the sheet's rules, as WorkbookBuilder numbers them.
        priorities = DslHelpers.rule_priorities(rules.map { |r| r[:priority] })
        rules = rules.zip(priorities).map { |r, priority| r[:priority] ? r : r.merge(priority: priority) }
        # Group rules by sqref
        grouped = {}
        rules.each do |rule|
          sqref = rule[:sqref]
          grouped[sqref] ||= []
          grouped[sqref] << rule
        end
        grouped.each do |sqref, sqref_rules|
          cf_attrs = { sqref: sqref }
          cf_attrs[:pivot] = "1" if sqref_rules.any? { |r| r[:pivot] }
          @builder.open_tag("conditionalFormatting", cf_attrs)
          sqref_rules.each do |rule|
            type = Elements::Enums.from_xml(:cf_type, rule[:type])
            cf_type = Elements::Enums.to_xml(:cf_type, type)

            r_attrs = { type: cf_type, priority: rule[:priority].to_s }
            r_attrs[:operator] = Elements::Enums.to_xml(:cf_operator, rule[:operator]) if rule[:operator]
            did = rule[:differential_format_id]
            r_attrs[:dxfId] = did.to_s if did
            r_attrs[:stopIfTrue] = "1" if rule[:stop_if_true]
            r_attrs[:aboveAverage] = "0" if rule[:above_average] == false
            r_attrs[:equalAverage] = "1" if rule[:equal_average]
            r_attrs[:rank] = rule[:rank].to_s if rule[:rank]
            r_attrs[:percent] = "1" if rule[:percent]
            r_attrs[:bottom] = "1" if rule[:bottom]
            r_attrs[:text] = rule[:text].to_s if rule[:text]
            r_attrs[:timePeriod] = Elements::Enums.to_xml(:cf_time_period, rule[:time_period]) if rule[:time_period]
            r_attrs[:stdDev] = rule[:standard_deviation].to_s if rule[:standard_deviation]

            case type
            when :color_scale
              @builder.open_tag("cfRule", r_attrs)
              cs = rule[:color_scale] || {}
              colors = cs[:colors] || [
                "FFF8696B", # Red
                "FFFFEB84", # Yellow
                "FF63BE7B"  # Green
              ]
              thresholds = cs[:thresholds] || (colors.size == 2 ? [{ type: :min }, { type: :max }] : [{ type: :min }, { type: :percent, value: "50" }, { type: :max }])
              @builder.tag("colorScale") do |b|
                thresholds.each do |threshold|
                  threshold_attrs = { type: Elements::Enums.to_xml(:cfvo_type, threshold[:type]) }
                  threshold_attrs[:val] = threshold[:value].to_s if threshold[:value]
                  threshold_attrs[:gte] = "0" if threshold[:greater_than_or_equal] == false
                  b.empty_tag("cfvo", threshold_attrs)
                end
                colors.each do |c|
                  b.empty_tag("color", c.is_a?(Elements::Color) || c.is_a?(Hash) ? Utils.color_attributes(c) : { rgb: c.to_s })
                end
              end
              @builder.close_tag("cfRule")
            when :data_bar
              @builder.open_tag("cfRule", r_attrs)
              db = rule[:data_bar] || {}
              db_color = db[:color] || "FF5A8DD4"
              thresholds = db[:thresholds] || [
                { type: :min },
                { type: :max }
              ]
              db_attrs = {}
              db_attrs[:minLength] = db[:min_length].to_s if db[:min_length]
              db_attrs[:maxLength] = db[:max_length].to_s if db[:max_length]
              db_attrs[:showValue] = db[:show_value] ? "1" : "0" unless db[:show_value].nil?

              @builder.tag("dataBar", db_attrs) do |b|
                thresholds.each do |threshold|
                  threshold_attrs = { type: Elements::Enums.to_xml(:cfvo_type, threshold[:type]) }
                  threshold_attrs[:val] = threshold[:value].to_s if threshold[:value]
                  threshold_attrs[:gte] = "0" if threshold[:greater_than_or_equal] == false
                  b.empty_tag("cfvo", threshold_attrs)
                end
                b.empty_tag("color", Utils.color_attributes(db_color.is_a?(Hash) ? db_color : Elements::Color.normalize(db_color)))
              end
              @builder.close_tag("cfRule")
            when :icon_set
              @builder.open_tag("cfRule", r_attrs)
              is = rule[:icon_set] || {}
              raw_icon_style = is[:icon_style] || "3Arrows"
              icon_style = Elements::Enums.to_xml(:cf_icon_set, raw_icon_style)
              thresholds = is[:thresholds] || if icon_style.to_s.start_with?("4")
                                                [
                                                  { type: :percent, value: "0" },
                                                  { type: :percent, value: "25" },
                                                  { type: :percent, value: "50" },
                                                  { type: :percent, value: "75" }
                                                ]
                                              elsif icon_style.to_s.start_with?("5")
                                                [
                                                  { type: :percent, value: "0" },
                                                  { type: :percent, value: "20" },
                                                  { type: :percent, value: "40" },
                                                  { type: :percent, value: "60" },
                                                  { type: :percent, value: "80" }
                                                ]
                                              else
                                                [
                                                  { type: :percent, value: "0" },
                                                  { type: :percent, value: "33" },
                                                  { type: :percent, value: "67" }
                                                ]
                                              end
              is_attrs = { iconSet: icon_style }
              is_attrs[:reverse] = is[:reverse] ? "1" : "0" unless is[:reverse].nil?
              is_attrs[:percent] = is[:percent] ? "1" : "0" unless is[:percent].nil?
              is_attrs[:showValue] = is[:show_value] ? "1" : "0" unless is[:show_value].nil?

              @builder.tag("iconSet", is_attrs) do |b|
                thresholds.each do |threshold|
                  threshold_attrs = { type: Elements::Enums.to_xml(:cfvo_type, threshold[:type]) }
                  threshold_attrs[:val] = threshold[:value].to_s if threshold[:value]
                  threshold_attrs[:gte] = "0" if threshold[:greater_than_or_equal] == false
                  b.empty_tag("cfvo", threshold_attrs)
                end
              end
              @builder.close_tag("cfRule")
            else
              formulas = Array(rule[:formulas])
              if formulas.empty?
                @builder.empty_tag("cfRule", r_attrs)
              else
                @builder.open_tag("cfRule", r_attrs)
                formulas.each do |f|
                  @builder.tag("formula") { |b| b.text(formula_in_file(f)) }
                end
                @builder.close_tag("cfRule")
              end
            end
          end
          @builder.close_tag("conditionalFormatting")
        end
      end

      def write_data_validations(validations)
        validations = validations.map { |v| v.is_a?(Elements::MetadataRecord) ? v.to_h : v }
        validations = validations.reject { |dv| dv[:sqref].nil? || dv[:sqref].to_s.empty? }
        return if validations.empty?

        @builder.open_tag("dataValidations", { count: validations.size.to_s })
        validations.each do |dv|
          if dv[:in].is_a?(Array)
            dv = dv.dup
            dv[:type] = "list"
            dv[:formula1] = %("#{dv[:in].join(",")}")
          end
          dv_attrs = { sqref: dv[:sqref] }
          dv_type = dv[:type]
          dv_attrs[:type] = Elements::Enums.to_xml(:data_validation_type, dv_type) if dv_type
          dv_attrs[:operator] = Elements::Enums.to_xml(:data_validation_operator, dv[:operator]) if dv[:operator]
          dv_attrs[:allowBlank] = "1" if dv[:allow_blank]
          show_input = if dv.key?(:show_input_message)
                         dv[:show_input_message]
                       else
                         !dv[:prompt].nil? || !dv[:prompt_title].nil?
                       end
          dv_attrs[:showInputMessage] = "1" if show_input

          show_error = if dv.key?(:show_error_message)
                         dv[:show_error_message]
                       else
                         !dv[:error].nil? || !dv[:error_title].nil?
                       end
          dv_attrs[:showErrorMessage] = "1" if show_error

          dv_attrs[:errorStyle] = Elements::Enums.to_xml(:data_validation_error_style, dv[:error_style]) if dv[:error_style]
          dv_attrs[:errorTitle] = Utils.file_line_breaks(dv[:error_title]) if dv[:error_title]
          dv_attrs[:error] = Utils.file_line_breaks(dv[:error]) if dv[:error]
          dv_attrs[:promptTitle] = Utils.file_line_breaks(dv[:prompt_title]) if dv[:prompt_title]
          dv_attrs[:prompt] = Utils.file_line_breaks(dv[:prompt]) if dv[:prompt]
          dv_attrs[:showDropDown] = "1" if dv[:hide_drop_down]
          dv_attrs[:imeMode] = Elements::Enums.to_xml(:data_validation_ime_mode, dv[:ime_mode]) if dv[:ime_mode]

          has_formulas = dv[:formula1] || dv[:formula2]
          if has_formulas
            @builder.open_tag("dataValidation", dv_attrs)
            @builder.tag("formula1") { |b| b.text(FormulaNames.to_file(dv[:formula1].to_s)) } if dv[:formula1]
            @builder.tag("formula2") { |b| b.text(FormulaNames.to_file(dv[:formula2].to_s)) } if dv[:formula2]
            @builder.close_tag("dataValidation")
          else
            @builder.empty_tag("dataValidation", dv_attrs)
          end
        end
        @builder.close_tag("dataValidations")
      end

      def write_hyperlinks(links)
        @builder.open_tag("hyperlinks")
        links.each_with_index do |link, idx|
          link = link.to_h if link.is_a?(Elements::MetadataRecord)
          cell_ref = link[:cell] || link[:ref]
          h_attrs = { ref: cell_ref }
          h_attrs[:"r:id"] = "rId#{link[:_rid] || (idx + 1)}" if link[:url]
          h_attrs[:location] = link[:location] if link[:location]
          h_attrs[:display] = link[:display] if link[:display]
          h_attrs[:tooltip] = link[:tooltip] if link[:tooltip]
          @builder.empty_tag("hyperlink", h_attrs)
        end
        @builder.close_tag("hyperlinks")
      end

      def write_print_options(opts)
        opts = opts.to_h if opts.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:gridLines] = "1" if opts[:grid_lines]
        attrs[:gridLinesSet] = opts[:grid_lines_set] ? "1" : "0" unless opts[:grid_lines_set].nil?
        attrs[:headings] = "1" if opts[:headings]
        attrs[:horizontalCentered] = "1" if opts[:horizontal_centered]
        attrs[:verticalCentered] = "1" if opts[:vertical_centered]
        @builder.empty_tag("printOptions", attrs) unless attrs.empty?
      end

      def write_page_margins(margins)
        margins = margins.to_h if margins.is_a?(Elements::MetadataRecord)
        attrs = {
          left: (margins[:left] || 0.7).to_s,
          right: (margins[:right] || 0.7).to_s,
          top: (margins[:top] || 0.75).to_s,
          bottom: (margins[:bottom] || 0.75).to_s,
          header: (margins[:header] || 0.3).to_s,
          footer: (margins[:footer] || 0.3).to_s
        }
        @builder.empty_tag("pageMargins", attrs)
      end

      def write_page_setup(opts)
        opts = opts.to_h if opts.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:orientation] = Elements::Enums.to_xml(:orientation, opts[:orientation]) if opts[:orientation]
        attrs[:paperSize] = opts[:paper_size].to_s if opts[:paper_size]
        attrs[:scale] = opts[:scale].to_s if opts[:scale]
        attrs[:fitToWidth] = opts[:fit_to_width].to_s if opts[:fit_to_width]
        attrs[:fitToHeight] = opts[:fit_to_height].to_s if opts[:fit_to_height]
        attrs[:firstPageNumber] = opts[:first_page_number].to_s if opts[:first_page_number] && opts[:first_page_number].to_i >= 0
        attrs[:useFirstPageNumber] = "1" if opts[:use_first_page_number]
        attrs[:pageOrder] = Elements::Enums.to_xml(:page_order, opts[:page_order]) if opts[:page_order]
        attrs[:blackAndWhite] = "1" if opts[:black_and_white]
        attrs[:draft] = "1" if opts[:draft]
        attrs[:cellComments] = Elements::Enums.to_xml(:cell_comments, opts[:cell_comments]) if opts[:cell_comments]
        attrs[:horizontalDpi] = opts[:horizontal_dpi].to_s if opts[:horizontal_dpi]
        attrs[:verticalDpi] = opts[:vertical_dpi].to_s if opts[:vertical_dpi]
        attrs[:copies] = opts[:copies].to_s if opts[:copies]
        attrs[:errors] = Elements::Enums.to_xml(:cell_errors, opts[:cell_errors]) if opts[:cell_errors]
        attrs[:paperWidth] = opts[:paper_width].to_s if opts[:paper_width]
        attrs[:paperHeight] = opts[:paper_height].to_s if opts[:paper_height]
        attrs[:usePrinterDefaults] = opts[:use_printer_defaults] ? "1" : "0" unless opts[:use_printer_defaults].nil?
        @builder.empty_tag("pageSetup", attrs) unless attrs.empty?
      end

      def write_header_footer(opts)
        opts = opts.to_h if opts.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:differentOddEven] = "1" if opts[:different_odd_even]
        attrs[:differentFirst] = "1" if opts[:different_first]
        attrs[:scaleWithDoc] = opts[:scale_with_document] ? "1" : "0" unless opts[:scale_with_document].nil?
        attrs[:alignWithMargins] = opts[:align_with_margins] ? "1" : "0" unless opts[:align_with_margins].nil?
        texts = {
          "oddHeader" => opts[:odd_header], "oddFooter" => opts[:odd_footer], "evenHeader" => opts[:even_header],
          "evenFooter" => opts[:even_footer], "firstHeader" => opts[:first_header], "firstFooter" => opts[:first_footer]
        }.compact
        return if attrs.empty? && texts.empty?

        @builder.open_tag("headerFooter", attrs)
        texts.each { |name, text| @builder.tag(name) { |b| b.text(text.to_s) } }
        @builder.close_tag("headerFooter")
      end

      def write_row_breaks(breaks)
        write_breaks("rowBreaks", breaks, :row, 16_383)
      end

      def write_col_breaks(breaks)
        write_breaks("colBreaks", breaks, :col, 1_048_575)
      end

      # Writes the page breaks between rows or columns. +axis+ is the key that names a break besides +id+,
      # and +last+ the last column or row that a break reaches.
      #: (String tag, Array[untyped] breaks, Symbol axis, Integer last) -> void
      def write_breaks(tag, breaks, axis, last)
        entries = breaks.map do |brk|
          brk = brk.to_h if brk.is_a?(Elements::MetadataRecord)
          brk = { id: brk } unless brk.is_a?(Hash)
          attrs = { id: (brk[:id] || brk[axis] || 0).to_s, max: (brk[:max] || last).to_s, man: [1, true].include?(brk.fetch(:manual, brk.fetch(:man, true))) ? 1 : 0 }
          attrs[:min] = brk[:min].to_s if brk[:min]
          attrs[:pt] = 1 if brk[:pivot_table]
          attrs
        end
        @builder.open_tag(tag, { count: entries.size, manualBreakCount: entries.sum { |attrs| attrs[:man] } })
        entries.each { |attrs| @builder.empty_tag("brk", attrs) }
        @builder.close_tag(tag)
      end

      def write_cell_watches(watches)
        @builder.open_tag("cellWatches")
        watches.each do |w|
          @builder.empty_tag("cellWatch", { r: w.to_s })
        end
        @builder.close_tag("cellWatches")
      end

      def write_ignored_errors(errors)
        @builder.open_tag("ignoredErrors")
        errors.each do |ie|
          ie = ie.to_h if ie.is_a?(Elements::MetadataRecord)
          attrs = { sqref: ie[:sqref].to_s }
          attrs[:evalError] = "1" if ie[:evaluation_error]
          attrs[:twoDigitTextYear] = "1" if ie[:two_digit_text_year]
          attrs[:numberStoredAsText] = "1" if ie[:number_stored_as_text]
          attrs[:formula] = "1" if ie[:formula]
          attrs[:formulaRange] = "1" if ie[:formula_range]
          attrs[:unlockedFormula] = "1" if ie[:unlocked_formula]
          attrs[:emptyCellReference] = "1" if ie[:empty_cell_reference]
          attrs[:listDataValidation] = "1" if ie[:list_data_validation]
          attrs[:calculatedColumn] = "1" if ie[:calculated_column]
          @builder.empty_tag("ignoredError", attrs)
        end
        @builder.close_tag("ignoredErrors")
      end

      def write_phonetic_pr(props)
        props = props.to_h if props.is_a?(Elements::MetadataRecord)
        attrs = { fontId: (props[:font_id] || props["font_id"] || 0).to_s }
        type = props[:type] || props["type"]
        attrs[:type] = Elements::Enums.to_xml(:phonetic_type, type) if type
        align = props[:alignment] || props["alignment"]
        attrs[:alignment] = Elements::Enums.to_xml(:phonetic_alignment, align) if align
        @builder.empty_tag("phoneticPr", attrs)
      end

      def write_sheet_calc_pr(props)
        return unless props

        props = props.to_h if props.is_a?(Elements::MetadataRecord)
        attrs = {}
        attrs[:fullCalcOnLoad] = props[:full_calculation_on_load] ? "1" : "0" unless props[:full_calculation_on_load].nil?
        @builder.empty_tag("sheetCalcPr", attrs) unless attrs.empty?
      end

      def write_table_parts(tables, start_rid)
        @builder.open_tag("tableParts", { count: tables.size.to_s })
        tables.each_with_index do |_tbl, idx|
          rid = start_rid ? "rId#{start_rid + idx}" : "rId#{idx + 1}"
          @builder.empty_tag("tablePart", { "r:id": rid })
        end
        @builder.close_tag("tableParts")
      end

      # --- Sparklines (extLst) ---

      def write_sparklines(groups)
        @builder.open_tag("extLst")
        @builder.open_tag("ext", {
                            uri: "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}",
                            "xmlns:x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                          })
        @builder.open_tag("x14:sparklineGroups", {
                            "xmlns:xm": "http://schemas.microsoft.com/office/excel/2006/main"
                          })
        groups.each do |group|
          group = group.to_h if group.is_a?(Elements::MetadataRecord)
          sg_attrs = {}
          type = Elements::Enums.to_xml(:sparkline_type, group[:type]) if group[:type]
          sg_attrs[:type] = type unless type == "line" # The type without the attribute.
          disp_empty = group[:display_empty_cells_as]
          sg_attrs[:displayEmptyCellsAs] = Elements::Enums.to_xml(:display_empty_cells_as, disp_empty) if disp_empty
          sg_attrs[:markers] = flag_text(group[:markers])
          sg_attrs[:high] = flag_text(group[:high])
          sg_attrs[:low] = flag_text(group[:low])
          sg_attrs[:first] = flag_text(group[:first])
          sg_attrs[:last] = flag_text(group[:last])
          sg_attrs[:negative] = flag_text(group[:negative])
          max_val = group[:manual_max]
          min_val = group[:manual_min]
          sg_attrs[:manualMax] = max_val.to_s if max_val
          sg_attrs[:manualMin] = min_val.to_s if min_val
          sg_attrs[:lineWeight] = group[:line_weight].to_s if group[:line_weight]
          sg_attrs[:minAxisType] = Elements::Enums.to_xml(:sparkline_axis_type, group[:min_axis_type]) if group[:min_axis_type]
          sg_attrs[:maxAxisType] = Elements::Enums.to_xml(:sparkline_axis_type, group[:max_axis_type]) if group[:max_axis_type]
          sg_attrs[:displayXAxis] = flag_text(group[:display_x_axis])
          sg_attrs[:displayHidden] = flag_text(group[:display_hidden])
          sg_attrs[:rightToLeft] = flag_text(group[:right_to_left])

          @builder.open_tag("x14:sparklineGroup", sg_attrs)

          write_sparkline_color("x14:colorSeries", group[:color_series]) if group[:color_series]
          write_sparkline_color("x14:colorNegative", group[:color_negative]) if group[:color_negative]
          write_sparkline_color("x14:colorAxis", group[:color_axis]) if group[:color_axis]
          write_sparkline_color("x14:colorMarkers", group[:color_markers]) if group[:color_markers]
          write_sparkline_color("x14:colorFirst", group[:color_first]) if group[:color_first]
          write_sparkline_color("x14:colorLast", group[:color_last]) if group[:color_last]
          write_sparkline_color("x14:colorHigh", group[:color_high]) if group[:color_high]
          write_sparkline_color("x14:colorLow", group[:color_low]) if group[:color_low]

          @builder.open_tag("x14:sparklines")
          sparklines = group[:sparklines] || []
          sparklines.each do |sp|
            sp = sp.to_h if sp.is_a?(Elements::MetadataRecord)
            @builder.open_tag("x14:sparkline")
            @builder.open_tag("xm:f")
            @builder.text(sp[:formula])
            @builder.close_tag("xm:f")
            @builder.open_tag("xm:sqref")
            @builder.text(sp[:sqref])
            @builder.close_tag("xm:sqref")
            @builder.close_tag("x14:sparkline")
          end
          @builder.close_tag("x14:sparklines")
          @builder.close_tag("x14:sparklineGroup")
        end
        @builder.close_tag("x14:sparklineGroups")
        @builder.close_tag("ext")
        @builder.close_tag("extLst")
      end

      # A flag that is given is written, also when it says what the file means without it. nil writes nothing.
      def flag_text(flag)
        return if flag.nil?

        flag ? "1" : "0"
      end

      def write_sparkline_color(tag, color)
        attrs = color.is_a?(String) || color.is_a?(Symbol) ? { rgb: Xlsxrb::StyleBuilder.resolve_color(color) } : Utils.color_attributes(color)
        @builder.empty_tag(tag, attrs)
      end

      # --- Columns ---

      def write_columns(columns)
        default_width = @sheet_format.to_h[:default_column_width]
        @builder.open_tag("cols")
        columns.each do |col|
          if col.is_a?(Elements::Column)
            min = col.unmapped_data[:min] || (col.index + 1)
            max = col.unmapped_data[:max] || ((col.end_index || col.index) + 1)
            style_id = col.style_index
            width = col.width || (style_id ? default_width : nil)
            hidden = col.hidden?
            custom_width = col.custom_width? || col.width.nil?
            outline_level = col.outline_level
            collapsed = col.collapsed? || col.unmapped_data[:collapsed]
            best_fit = col.best_fit? || col.unmapped_data[:best_fit]
          else
            min = col[:min] || ((col[:index] || 0) + 1)
            max = col[:max] || ((col[:index] || 0) + 1)
            style_id = col[:style_index] || col[:style]
            width = col[:width] || (style_id ? default_width : nil)
            hidden = col[:hidden]
            custom_width = col[:custom_width] || col[:custom_width].nil? || col[:width].nil?
            outline_level = col[:outline_level]
            collapsed = col[:collapsed]
            best_fit = col[:best_fit]
          end
          attrs = {
            min: min.to_s,
            max: max.to_s
          }
          attrs[:width] = width.to_s if width
          attrs[:hidden] = "1" if hidden
          attrs[:customWidth] = "1" if custom_width && width
          attrs[:bestFit] = "1" if best_fit
          attrs[:outlineLevel] = outline_level.to_s if outline_level
          attrs[:collapsed] = "1" if collapsed
          attrs[:style] = style_id.to_s if style_id.is_a?(Integer)
          @builder.empty_tag("col", attrs)
        end
        @builder.close_tag("cols")
      end

      def write_cell(cell)
        ref = cell[:ref] || cell_ref(cell[:row_index], cell[:column_index])
        attrs = { r: ref }

        value = cell[:value]
        formula = cell[:formula]
        # For formula cells with cached values, infer type for booleans and strings
        type = cell[:type] || if formula
                                case value
                                when true, false then "b"
                                end
                              else
                                cell_type(value)
                              end
        attrs[:t] = type if type
        col_idx = cell[:column_index]
        col_style = @column_styles && col_idx ? @column_styles[col_idx] : nil
        cell_style_id = cell[:style_index]
        style_id = cell_style_id || col_style
        attrs[:s] = style_id.to_s if style_id.is_a?(Integer)

        if value.nil? && formula.nil?
          if cell_style_id.is_a?(Integer)
            attrs[:s] = cell_style_id.to_s
          else
            attrs.delete(:s)
          end
          @builder.empty_tag("c", attrs)
          return
        end

        @builder.open_tag("c", attrs)
        if formula
          f_attrs = {}
          formula_text = formula
          if formula.is_a?(Xlsxrb::Elements::Formula)
            formula_text = formula.expression
            formula_text = formula_text[1..] if formula_text.start_with?("=")
            f_attrs[:t] = formula.type.to_s if formula.type
            f_attrs[:ref] = formula.ref if formula.ref
            f_attrs[:si] = formula.shared_index.to_s if formula.shared_index
            f_attrs[:ca] = "1" if formula.calculate_always?
          else
            formula_text = formula_text[1..] if formula_text.is_a?(String) && formula_text.start_with?("=")
            f_type = cell[:formula_type] || cell[:type]
            if f_type && %i[array shared].include?(f_type.to_sym)
              f_attrs[:t] = f_type.to_s
              f_attrs[:ref] = cell[:formula_ref] || cell[:ref] if cell[:formula_ref] || (f_type.to_s == "array" && cell[:ref])
              f_attrs[:si] = cell[:formula_si].to_s if cell[:formula_si]
            end
            f_attrs[:ca] = "1" if cell[:formula_ca]
          end
          if f_attrs.empty?
            @builder.tag("f") { |b| b.text(formula_in_file(formula_text)) }
          else
            @builder.tag("f", f_attrs) { |b| b.text(formula_in_file(formula_text)) }
          end
        end
        v_val = if value.nil?
                  formula ? "0" : nil
                else
                  xml_cell_value(value, type)
                end
        @builder.tag("v") { |b| b.text(v_val) } unless v_val.nil?
        @builder.close_tag("c")
      end

      def cell_type(value)
        case value
        when String then "s" # will be shared string index
        when true, false then "b"
        end
      end

      def xml_cell_value(value, _type)
        case value
        when true then "1"
        when false then "0"
        else value.to_s
        end
      end

      def cell_ref(row_index, col_index)
        col_letter = column_letter(col_index)
        "#{col_letter}#{row_index + 1}"
      end

      def column_letter(index)
        Xlsxrb::Elements::Cell._column_letter(index)
      end

      # Writes the rest of a cell with an inline text, from the end of its start tag on.
      #: (String buf, String value) -> void
      def write_inline_text(buf, value)
        text = escape_text(value)
        buf << (XmlBuilder.outer_space?(text) ? '><is><t xml:space="preserve">' : "><is><t>") << text << "</t></is></c>"
      end

      #: (String buf, Elements::RichText rich_text) -> void
      def write_inline_rich_text(buf, rich_text)
        buf << "><is>"
        write_rich_text_runs(buf, rich_text)
        buf << "</is></c>"
      end

      #: (String buf, Elements::RichText rich_text) -> void
      def write_rich_text_runs(buf, rich_text)
        rich_text.runs.each do |run|
          # Every attribute of the font, nil where the font does not set it.
          font = run.font&.deconstruct_keys(nil)
          if font
            buf << "<r><rPr>"
            RUN_FONT_FLAGS.each do |key, on, off|
              flag = font[key]
              buf << (flag ? on : off) unless flag.nil?
            end
            if (underline = font[:underline])
              if underline == :single
                buf << "<u/>"
              else
                buf << '<u val="' << escape_xml(Elements::Enums.to_xml(:underline, underline)) << '"/>'
              end
            end
            if (vertical_align = font[:vertical_align])
              buf << '<vertAlign val="' << escape_xml(Elements::Enums.to_xml(:vertical_align_run, vertical_align)) << '"/>'
            end
            buf << '<sz val="' << escape_xml(font[:size]) << '"/>' if font[:size]
            if (color = font[:color])
              buf << "<color"
              Utils.color_attributes(color).each { |name, value| buf << " " << name.name << '="' << escape_xml(value) << '"' }
              buf << "/>"
            end
            buf << '<rFont val="' << escape_xml(font[:name]) << '"/>' if font[:name]
            buf << '<family val="' << escape_xml(font[:family]) << '"/>' if font[:family]
            buf << '<charset val="' << escape_xml(font[:charset]) << '"/>' if font[:charset]
            buf << '<scheme val="' << escape_xml(Elements::Enums.to_xml(:font_scheme, font[:scheme])) << '"/>' if font[:scheme]
            buf << "</rPr>"
          else
            buf << "<r>"
          end
          text = escape_text(run.text.to_s)
          buf << XmlBuilder.text_start_tag(text) << text << "</t></r>"
        end
      end

      FORMULA_C_TYPE_ATTRS = {
        "str" => ' t="str"',
        "b" => ' t="b"',
        "e" => ' t="e"'
      }.freeze
      private_constant :FORMULA_C_TYPE_ATTRS

      def resolve_formula_cached_value(val)
        case val
        when String
          ["str", val]
        when true
          %w[b 1]
        when false
          %w[b 0]
        when Xlsxrb::Elements::CellError
          ["e", val.code]
        when Time, DateTime
          [nil, Xlsxrb::Ooxml::Utils.datetime_to_serial(val, date1904: @date1904)]
        when Date
          [nil, Xlsxrb::Ooxml::Utils.date_to_serial(val, date1904: @date1904)]
        when TimeLike
          [nil, Xlsxrb::Ooxml::Utils.datetime_to_serial(TimeLike.to_time(val), date1904: @date1904)]
        when Integer, BigDecimal
          # A result with more digits than Excel reads is written as the nearest Float.
          [nil, val.to_s.size > DslHelpers::MAX_NUMBER_TEXT && val.to_f.finite? ? val.to_f : val]
        else
          [nil, val]
        end
      end

      INVALID_XML_CHARS_RE = /[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/
      ESCAPE_RE = /[&<>"']/
      ESCAPE_MAP = { "&" => "&amp;", "<" => "&lt;", ">" => "&gt;", '"' => "&quot;", "'" => "&apos;" }.freeze
      # What escape_text changes in valid text. This holds the characters that INVALID_XML_CHARS_RE does not
      # allow, as a list and not as the rest of some ranges, which takes less time for text that is not ASCII.
      TEXT_TO_ENCODE_RE = /[&<>"'\x00-\x08\x0B\x0C\x0E-\x1F]|_x|\uFFFE|\uFFFF/
      private_constant :INVALID_XML_CHARS_RE, :ESCAPE_RE, :ESCAPE_MAP, :TEXT_TO_ENCODE_RE

      # Returns a formula as a file holds it. A value of another kind, which a formula of a
      # conditional format may be, is returned as it is.
      def formula_in_file(formula)
        formula.is_a?(String) ? FormulaNames.to_file(formula) : formula
      end

      # Excel reads _x0041_ in a formula as the letter A, so the text of one is written as that of a cell is.
      def escape_formula(formula)
        text = formula_in_file(formula)
        text = XmlBuilder.encode_xstring(text) if text.is_a?(String) && text.include?("_x")
        escape_xml(text)
      end

      def escape_xml(value)
        str = value.to_s
        str = Utils.utf8_text(str) unless str.encoding.equal?(Encoding::UTF_8)
        Utils.reject_characters(str, INVALID_XML_CHARS_RE) if str.match?(INVALID_XML_CHARS_RE)
        str.match?(ESCAPE_RE) ? str.gsub(ESCAPE_RE, ESCAPE_MAP) : str
      end

      # Escapes cell text: encodes it as ST_Xstring (XmlBuilder.encode_xstring), so that
      # text that looks like _xHHHH_ and characters XML 1.0 cannot hold are read back as
      # written, then escapes the XML special characters.
      def escape_text(value)
        str = value.to_s
        return str if str.ascii_only? && !str.match?(XmlBuilder::ASCII_TEXT_TO_ENCODE_RE)

        str = Utils.utf8_text(str) unless str.encoding.equal?(Encoding::UTF_8)
        XmlBuilder.valid_text!(str)
        return str unless str.match?(TEXT_TO_ENCODE_RE)

        str = XmlBuilder.encode_xstring(str)
        str.match?(ESCAPE_RE) ? str.gsub(ESCAPE_RE, ESCAPE_MAP) : str
      end
    end
  end
end
