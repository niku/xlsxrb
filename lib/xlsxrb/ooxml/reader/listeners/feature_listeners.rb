# frozen_string_literal: true

# rbs_inline: enabled

require "rexml/parsers/sax2parser"
require "rexml/sax2listener"

module Xlsxrb
  module Ooxml
    class Reader
      # SAX2 listener for parsing <autoFilter> element.
      class AutoFilterListener
        include REXML::SAX2Listener

        attr_reader :ref, :filter_columns

        def initialize
          @ref = nil
          @filter_columns = {}
          @current_col_id = nil
          @current_filter = nil
          @inside_custom_filters = false
          @custom_filters_list = []
          @custom_filters_and = false
          @filter_values = []
          @filter_blank = false
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "autoFilter"
            @ref = attributes["ref"]
          when "filterColumn"
            @current_col_id = attributes["colId"]&.to_i
            @fc_hidden_button = Utils.true_text?(attributes["hiddenButton"])
            @fc_show_button = Utils.false_text?(attributes["showButton"]) ? false : nil
          when "filters"
            @filter_blank = Utils.true_text?(attributes["blank"])
            @filter_calendar_type = attributes["calendarType"]
            @filter_values = []
            @date_group_items = []
          when "filter"
            val = attributes["val"]
            @filter_values << Utils.read_line_breaks(val) if val
          when "dateGroupItem"
            dg = { date_time_grouping: attributes["dateTimeGrouping"] }
            dg[:year] = attributes["year"].to_i if attributes["year"]
            dg[:month] = attributes["month"].to_i if attributes["month"]
            dg[:day] = attributes["day"].to_i if attributes["day"]
            dg[:hour] = attributes["hour"].to_i if attributes["hour"]
            dg[:minute] = attributes["minute"].to_i if attributes["minute"]
            dg[:second] = attributes["second"].to_i if attributes["second"]
            @date_group_items << dg
          when "customFilters"
            @inside_custom_filters = true
            @custom_filters_and = Utils.true_text?(attributes["and"])
            @custom_filters_list = []
          when "customFilter"
            @custom_filters_list << { operator: attributes["operator"], val: Utils.read_line_breaks(attributes["val"]) } if @inside_custom_filters
          when "dynamicFilter"
            df = { type: :dynamic, dynamic_type: attributes["type"] }
            df[:val] = attributes["val"].to_f if attributes["val"]
            df[:val_iso] = attributes["valIso"] if attributes["valIso"]
            df[:max_val] = attributes["maxVal"].to_f if attributes["maxVal"]
            df[:max_val_iso] = attributes["maxValIso"] if attributes["maxValIso"]
            @current_filter = df
          when "top10"
            t10 = {
              type: :top10,
              # ECMA-376 gives top the default true: without the attribute the filter
              # takes the top values, not the bottom ones.
              top: !%w[0 false].include?(attributes["top"]),
              percent: %w[1 true].include?(attributes["percent"]),
              val: attributes["val"]&.to_f&.to_i
            }
            t10[:filter_val] = attributes["filterVal"].to_f if attributes["filterVal"]
            @current_filter = t10
          when "colorFilter"
            cf = { type: :color_filter, dxf_id: attributes["dxfId"]&.to_i }
            cf[:cell_color] = false if Utils.false_text?(attributes["cellColor"])
            @current_filter = cf
          when "iconFilter"
            icf = { type: :icon_filter, icon_set: attributes["iconSet"] }
            icf[:icon_id] = attributes["iconId"].to_i if attributes["iconId"]
            @current_filter = icf
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "filters"
            f = { type: :filters }
            f[:blank] = true if @filter_blank
            f[:calendar_type] = @filter_calendar_type if @filter_calendar_type
            f[:values] = @filter_values unless @filter_values.empty?
            f[:date_group_items] = @date_group_items unless @date_group_items.empty?
            @current_filter = f
          when "customFilters"
            if @custom_filters_list.size == 1
              cf = @custom_filters_list.first
              @current_filter = { type: :custom, operator: cf[:operator], val: cf[:val] }
            else
              @current_filter = { type: :custom, filters: @custom_filters_list, and: @custom_filters_and }
            end
            @inside_custom_filters = false
          when "filterColumn"
            # A column without criteria can still have its button hidden.
            filter = @current_filter || {}
            filter[:hidden_button] = true if @fc_hidden_button
            filter[:show_button] = false if @fc_show_button == false
            @filter_columns[@current_col_id] = filter if @current_col_id && !filter.empty?
            @current_col_id = nil
            @current_filter = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <sortState> element.
      class SortStateListener
        include REXML::SAX2Listener

        attr_reader :sort_state

        def initialize
          @sort_state = nil
          @inside_sort_state = false
          @sort_conditions = []
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "sortState"
            @inside_sort_state = true
            ss = { ref: attributes["ref"], sort_conditions: [] }
            ss[:column_sort] = true if Utils.true_text?(attributes["columnSort"])
            ss[:case_sensitive] = true if Utils.true_text?(attributes["caseSensitive"])
            ss[:sort_method] = attributes["sortMethod"] if attributes["sortMethod"]
            @sort_state = ss
          when "sortCondition"
            return unless @inside_sort_state

            sc = { ref: attributes["ref"] }
            sc[:descending] = true if Utils.true_text?(attributes["descending"])
            sc[:sort_by] = attributes["sortBy"] if attributes["sortBy"]
            sc[:custom_list] = attributes["customList"] if attributes["customList"]
            dxf = attributes["dxfId"]
            sc[:dxf_id] = dxf.to_i if dxf
            sc[:icon_set] = attributes["iconSet"] if attributes["iconSet"]
            iid = attributes["iconId"]
            sc[:icon_id] = iid.to_i if iid
            @sort_conditions << sc
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          return unless name == "sortState" && @inside_sort_state

          @sort_state[:sort_conditions] = @sort_conditions
          @inside_sort_state = false
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing docProps/app.xml.
      class AppPropertiesListener
        include REXML::SAX2Listener

        attr_reader :properties

        def initialize
          @properties = {}
          @current_field = nil
          @text_buffer = +""
          @inside_vector = false
          @vector_items = []
          @heading_pairs = []
          @titles_of_parts = []
          @inside_heading_pairs = false
          @inside_titles_of_parts = false
          @inside_variant = false
        end

        def start_element(_uri, local_name, qname, _attributes)
          name = element_name(local_name, qname)
          case name
          when "Application", "AppVersion", "Company", "Manager", "DocSecurity", "ScaleCrop",
               "LinksUpToDate", "SharedDoc", "HyperlinkBase", "HyperlinksChanged"
            @current_field = name
            @text_buffer = +""
          when "HeadingPairs"
            @inside_heading_pairs = true
          when "TitlesOfParts"
            @inside_titles_of_parts = true
          when "variant"
            @inside_variant = true
            @text_buffer = +""
          when "lpstr", "i4"
            @text_buffer = +""
          end
        end

        def characters(text)
          @text_buffer << text
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "Application"
            val = @text_buffer.dup
            @properties[:application] = val
            @properties[:app_name] = val
            @current_field = nil
          when "AppVersion"
            @properties[:app_version] = @text_buffer.dup
            @current_field = nil
          when "Company"
            @properties[:company] = @text_buffer.dup
            @current_field = nil
          when "Manager"
            @properties[:manager] = @text_buffer.dup
            @current_field = nil
          when "DocSecurity"
            @properties[:doc_security] = @text_buffer.to_i
            @current_field = nil
          when "ScaleCrop"
            @properties[:scale_crop] = %w[true 1].include?(@text_buffer)
            @current_field = nil
          when "LinksUpToDate"
            @properties[:links_up_to_date] = %w[true 1].include?(@text_buffer)
            @current_field = nil
          when "SharedDoc"
            @properties[:shared_doc] = %w[true 1].include?(@text_buffer)
            @current_field = nil
          when "HyperlinkBase"
            @properties[:hyperlink_base] = @text_buffer.dup
            @current_field = nil
          when "HyperlinksChanged"
            @properties[:hyperlinks_changed] = %w[true 1].include?(@text_buffer)
            @current_field = nil
          when "lpstr"
            if @inside_titles_of_parts
              @titles_of_parts << @text_buffer.dup
            elsif @inside_heading_pairs && @inside_variant
              @vector_items << @text_buffer.dup
            end
          when "i4"
            @vector_items << @text_buffer.to_i if @inside_heading_pairs && @inside_variant
          when "variant"
            @inside_variant = false
          when "HeadingPairs"
            # Convert flat array to pairs: [label, count, label, count, ...]
            @heading_pairs = @vector_items.each_slice(2).to_a
            @vector_items = []
            @inside_heading_pairs = false
            @properties[:heading_pairs] = @heading_pairs
          when "TitlesOfParts"
            @inside_titles_of_parts = false
            @properties[:titles_of_parts] = @titles_of_parts
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing docProps/core.xml.
      class CorePropertiesListener
        include REXML::SAX2Listener

        attr_reader :properties

        FIELD_MAP = {
          "title" => :title,
          "subject" => :subject,
          "creator" => :creator,
          "keywords" => :keywords,
          "description" => :description,
          "lastModifiedBy" => :last_modified_by,
          "revision" => :revision,
          "created" => :created,
          "modified" => :modified,
          "category" => :category,
          "contentStatus" => :content_status,
          "language" => :language
        }.freeze

        def initialize
          @properties = {}
          @current_field = nil
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, _attributes)
          name = element_name(local_name, qname)
          return unless FIELD_MAP.key?(name)

          @current_field = FIELD_MAP[name]
          @text_buffer = +""
        end

        def characters(text)
          @text_buffer << text if @current_field
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          return unless @current_field && FIELD_MAP.key?(name)

          unless @text_buffer.empty?
            if %i[created modified].include?(@current_field)
              begin
                @properties[@current_field] = Elements::CoreProperties.parse_timestamp(@text_buffer, name: @current_field)
              rescue ArgumentError
                nil
              end
            else
              @properties[@current_field] = @text_buffer.dup
            end
          end
          @current_field = nil
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing custom properties (docProps/custom.xml).
      class CustomPropertiesListener
        include REXML::SAX2Listener

        attr_reader :properties

        def initialize
          @properties = []
          @current_name = nil
          @current_link_target = nil
          @current_type = nil
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "property"
            @current_name = attributes["name"]
            @current_link_target = attributes["linkTarget"]
          when "lpwstr"
            @current_type = :string
            @text_buffer = +""
          when "i4"
            @current_type = :integer
            @text_buffer = +""
          when "r8"
            @current_type = :float
            @text_buffer = +""
          when "bool"
            @current_type = :boolean
            @text_buffer = +""
          when "filetime"
            @current_type = :date
            @text_buffer = +""
          end
        end

        def characters(text)
          @text_buffer << text if @current_type
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "property"
            @current_name = nil
            @current_link_target = nil
          when "lpwstr", "i4", "r8", "bool", "filetime"
            if @current_name
              prop_type = @current_type
              value = case prop_type
                      when :integer then @text_buffer.to_i
                      when :float then @text_buffer.to_f
                      when :boolean then @text_buffer == "true"
                      when :date
                        begin
                          Elements::CustomProperty.parse_w3cdtf_timestamp(@text_buffer, name: :date)
                        rescue ArgumentError
                          prop_type = :string
                          @text_buffer.dup
                        end
                      else @text_buffer.dup
                      end
              entry = { name: @current_name, value: value, type: prop_type }
              entry[:link_target] = @current_link_target if @current_link_target
              @properties << entry
            end
            @current_type = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <sheetPr> element (tabColor, outlinePr).
      class SheetPropertiesListener
        include REXML::SAX2Listener

        attr_reader :properties, :sheet_calc_properties

        def initialize
          @properties = {}
          @sheet_calc_properties = nil
          @inside_sheet_pr = false
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "sheetPr"
            @inside_sheet_pr = true
            sh = attributes["syncHorizontal"]
            @properties[:sync_horizontal] = %w[1 true].include?(sh) unless sh.nil?
            sv = attributes["syncVertical"]
            @properties[:sync_vertical] = %w[1 true].include?(sv) unless sv.nil?
            @properties[:sync_ref] = attributes["syncRef"] if attributes["syncRef"]
            te = attributes["transitionEvaluation"]
            @properties[:transition_evaluation] = %w[1 true].include?(te) unless te.nil?
            tent = attributes["transitionEntry"]
            @properties[:transition_entry] = %w[1 true].include?(tent) unless tent.nil?
            @properties[:code_name] = attributes["codeName"] if attributes["codeName"]
            fm = attributes["filterMode"]
            @properties[:filter_mode] = %w[1 true].include?(fm) unless fm.nil?
            pub = attributes["published"]
            @properties[:published] = %w[1 true].include?(pub) unless pub.nil?
            efcc = attributes["enableFormatConditionsCalculation"]
            @properties[:enable_format_conditions_calculation] = %w[1 true].include?(efcc) unless efcc.nil?
          when "tabColor"
            if @inside_sheet_pr
              # A color that is none is left out, as it is everywhere else.
              @properties[:tab_color] = attributes["rgb"] if attributes["rgb"]&.match?(/\A(?:\h{2})?\h{6}\z/)
              @properties[:tab_color_theme] = attributes["theme"].to_i if attributes["theme"]
              @properties[:tab_color_tint] = attributes["tint"].to_f if attributes["tint"]
              @properties[:tab_color_indexed] = attributes["indexed"].to_i if attributes["indexed"]
              @properties[:tab_color_auto] = %w[1 true].include?(attributes["auto"]) if attributes["auto"]
            end
          when "outlinePr"
            if @inside_sheet_pr
              apply_s = attributes["applyStyles"]
              @properties[:apply_styles] = %w[1 true].include?(apply_s) unless apply_s.nil?
              sb = attributes["summaryBelow"]
              @properties[:summary_below] = %w[1 true].include?(sb) unless sb.nil?
              sr = attributes["summaryRight"]
              @properties[:summary_right] = %w[1 true].include?(sr) unless sr.nil?
              sos = attributes["showOutlineSymbols"]
              @properties[:show_outline_symbols] = %w[1 true].include?(sos) unless sos.nil?
              @properties[:outline_properties] = {
                apply_styles: @properties[:apply_styles],
                summary_below: @properties[:summary_below],
                summary_right: @properties[:summary_right],
                show_outline_symbols: @properties[:show_outline_symbols]
              }.compact
            end
          when "pageSetUpPr"
            if @inside_sheet_pr
              ftp = attributes["fitToPage"]
              @properties[:fit_to_page] = %w[1 true].include?(ftp) unless ftp.nil?
              apb = attributes["autoPageBreaks"]
              @properties[:auto_page_breaks] = %w[1 true].include?(apb) unless apb.nil?
              @properties[:page_setup_properties] = {
                fit_to_page: @properties[:fit_to_page],
                auto_page_breaks: @properties[:auto_page_breaks]
              }.compact
            end
          when "sheetCalcPr"
            fcol = attributes["fullCalcOnLoad"]
            @sheet_calc_properties = { full_calc_on_load: %w[1 true].include?(fcol) } unless fcol.nil?
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          @inside_sheet_pr = false if name == "sheetPr"
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <sheetProtection> element.
      class SheetProtectionListener
        include REXML::SAX2Listener

        attr_reader :protection

        def initialize
          @protection = nil
        end

        ALLOW_ATTR_MAP = {
          "objects" => :allow_objects, "scenarios" => :allow_scenarios,
          "formatCells" => :allow_format_cells, "formatColumns" => :allow_format_columns,
          "formatRows" => :allow_format_rows, "insertColumns" => :allow_insert_columns,
          "insertRows" => :allow_insert_rows, "insertHyperlinks" => :allow_insert_hyperlinks,
          "deleteColumns" => :allow_delete_columns, "deleteRows" => :allow_delete_rows,
          "selectLockedCells" => :allow_select_locked_cells, "sort" => :allow_sort,
          "autoFilter" => :allow_auto_filter, "pivotTables" => :allow_pivot_tables,
          "selectUnlockedCells" => :allow_select_unlocked_cells
        }.freeze
        META_ATTR_MAP = {
          "algorithmName" => :algorithm_name,
          "hashValue" => :hash_value, "saltValue" => :salt_value
        }.freeze

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "sheetProtection"

          prot = {}
          # In ECMA-376 CT_SheetProtection, sheet="1" enables protection while every action
          # attribute is 1 (true) when prohibited and 0 (false) when allowed.
          prot[:sheet] = attributes.key?("sheet") ? %w[1 true].include?(attributes["sheet"]) : false
          ALLOW_ATTR_MAP.each do |xml_attr, sym|
            val = attributes[xml_attr]
            prot[sym] = !%w[1 true].include?(val) unless val.nil?
          end
          META_ATTR_MAP.each do |xml_attr, sym|
            val = attributes[xml_attr]
            prot[sym] = val unless val.nil?
          end
          pw = attributes["password"]
          prot[:legacy_password_hash] = pw if pw && !pw.empty?
          prot[:spin_count] = attributes["spinCount"].to_i if attributes.key?("spinCount")
          @protection = prot
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <protectedRanges> element.
      class ProtectedRangesListener
        include REXML::SAX2Listener

        attr_reader :ranges

        def initialize
          @ranges = []
          @current = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "protectedRange"
            pr = {}
            pr[:sqref] = attributes["sqref"] if attributes["sqref"]
            pr[:name] = attributes["name"] if attributes["name"]
            pw = attributes["password"]
            pr[:legacy_password_hash] = pw if pw && !pw.empty?
            pr[:security_descriptor] = attributes["securityDescriptor"] if attributes["securityDescriptor"]
            pr[:algorithm_name] = attributes["algorithmName"] if attributes["algorithmName"]
            pr[:hash_value] = attributes["hashValue"] if attributes["hashValue"]
            pr[:salt_value] = attributes["saltValue"] if attributes["saltValue"]
            pr[:spin_count] = attributes["spinCount"].to_i if attributes["spinCount"]
            @current = pr
          when "securityDescriptor"
            @in_sd = true
            @sd_text = +""
          end
        end

        def characters(text)
          @sd_text << text if @in_sd
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "securityDescriptor"
            (@current[:security_descriptors] ||= []) << @sd_text if @current
            @in_sd = false
          when "protectedRange"
            @ranges << @current if @current
            @current = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <cellWatches> element.
      class CellWatchesListener
        include REXML::SAX2Listener

        attr_reader :watches

        def initialize
          @watches = []
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          @watches << attributes["r"] if name == "cellWatch" && attributes["r"]
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <ignoredErrors> element.
      class IgnoredErrorsListener
        include REXML::SAX2Listener

        attr_reader :errors

        def initialize
          @errors = []
        end

        IGNORED_ERROR_BOOL_ATTRS = {
          "evalError" => :eval_error, "twoDigitTextYear" => :two_digit_text_year,
          "numberStoredAsText" => :number_stored_as_text, "formula" => :formula,
          "formulaRange" => :formula_range, "unlockedFormula" => :unlocked_formula,
          "emptyCellReference" => :empty_cell_reference, "listDataValidation" => :list_data_validation,
          "calculatedColumn" => :calculated_column
        }.freeze

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "ignoredError" && attributes["sqref"]

          ie = { sqref: attributes["sqref"] }
          IGNORED_ERROR_BOOL_ATTRS.each do |xml_attr, sym|
            ie[sym] = true if Utils.true_text?(attributes[xml_attr])
          end
          @errors << ie
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <dataConsolidate> element.
      class DataConsolidateListener
        include REXML::SAX2Listener

        attr_reader :result

        def initialize
          @result = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "dataConsolidate"
            @result = {}
            @result[:function] = attributes["function"] if attributes["function"]
            @result[:start_labels] = true if %w[1 true].include?(attributes["startLabels"])
            @result[:left_labels] = true if %w[1 true].include?(attributes["leftLabels"])
            @result[:top_labels] = true if %w[1 true].include?(attributes["topLabels"])
            @result[:link] = true if %w[1 true].include?(attributes["link"])
            @result[:data_refs] = []
          when "dataRef"
            # A range in another workbook is named by a relationship, which a new file does not have.
            if @result && !attributes["r:id"]
              ref = {}
              ref[:ref] = attributes["ref"] if attributes["ref"]
              ref[:name] = attributes["name"] if attributes["name"]
              ref[:sheet] = attributes["sheet"] if attributes["sheet"]
              @result[:data_refs] << ref
            end
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <scenarios> element.
      class ScenariosListener
        include REXML::SAX2Listener

        attr_reader :result

        def initialize
          @result = nil
          @current_scenario = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "scenarios"
            @result = { scenarios: [] }
            @result[:current] = attributes["current"].to_i if attributes["current"]
            @result[:show] = attributes["show"].to_i if attributes["show"]
            @result[:sqref] = attributes["sqref"] if attributes["sqref"]
          when "scenario"
            if @result
              sc = { name: attributes["name"], input_cells: [] }
              sc[:locked] = true if %w[1 true].include?(attributes["locked"])
              sc[:hidden] = true if %w[1 true].include?(attributes["hidden"])
              sc[:user] = attributes["user"] if attributes["user"]
              sc[:comment] = attributes["comment"] if attributes["comment"]
              @current_scenario = sc
            end
          when "inputCells"
            if @current_scenario
              ic = { r: attributes["r"], val: attributes["val"] }
              ic[:deleted] = true if %w[1 true].include?(attributes["deleted"])
              ic[:undone] = true if %w[1 true].include?(attributes["undone"])
              ic[:num_fmt_id] = attributes["numFmtId"].to_i if attributes["numFmtId"]
              @current_scenario[:input_cells] << ic
            end
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          return unless name == "scenario" && @current_scenario && @result

          @result[:scenarios] << @current_scenario
          @current_scenario = nil
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <sheetFormatPr> element.
      class SheetFormatListener
        include REXML::SAX2Listener

        attr_reader :properties

        def initialize
          @properties = {}
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "sheetFormatPr"

          drh = attributes["defaultRowHeight"]
          @properties[:default_row_height] = drh.to_f if drh
          dcw = attributes["defaultColWidth"]
          if dcw
            @properties[:default_column_width] = dcw.to_f
            @properties[:default_col_width] = dcw.to_f
          end
          bcw = attributes["baseColWidth"]
          if bcw
            @properties[:base_column_width] = bcw.to_i
            @properties[:base_col_width] = bcw.to_i
          end
          olr = attributes["outlineLevelRow"]
          @properties[:outline_level_row] = olr.to_i if olr
          olc = attributes["outlineLevelCol"]
          if olc
            @properties[:outline_level_column] = olc.to_i
            @properties[:outline_level_col] = olc.to_i
          end
          ch = attributes["customHeight"]
          @properties[:custom_height] = true if %w[1 true].include?(ch)
          zh = attributes["zeroHeight"]
          @properties[:zero_height] = true if %w[1 true].include?(zh)
          tt = attributes["thickTop"]
          @properties[:thick_top] = true if %w[1 true].include?(tt)
          tb = attributes["thickBottom"]
          @properties[:thick_bottom] = true if %w[1 true].include?(tb)
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <sheetViews><sheetView>, <pane>, and <selection>.
      class SheetViewListener
        include REXML::SAX2Listener

        attr_reader :view, :pane, :selections, :pivot_selections

        def initialize
          @view = {}
          @pane = nil
          @selections = []
          @pivot_selections = []
          @inside_sheet_views = false
          @view_read = false
          @current_pivot_selection = nil
          @current_pivot_area = nil
          @current_pivot_ref = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "sheetViews"
            @inside_sheet_views = true
          when "sheetView"
            return unless @inside_sheet_views
            # A sheet of a workbook with several windows has a view for each of them. One is written, which is the first.
            return @inside_sheet_views = false if @view_read

            @view_read = true
            wp = attributes["windowProtection"]
            @view[:window_protection] = %w[1 true].include?(wp) unless wp.nil?
            sf = attributes["showFormulas"]
            @view[:show_formulas] = %w[1 true].include?(sf) unless sf.nil?
            sgl = attributes["showGridLines"]
            @view[:show_grid_lines] = %w[1 true].include?(sgl) unless sgl.nil?
            srch = attributes["showRowColHeaders"]
            @view[:show_row_column_headers] = %w[1 true].include?(srch) unless srch.nil?
            szv = attributes["showZeros"]
            @view[:show_zeros] = %w[1 true].include?(szv) unless szv.nil?
            rtl = attributes["rightToLeft"]
            @view[:right_to_left] = %w[1 true].include?(rtl) unless rtl.nil?
            ts = attributes["tabSelected"]
            @view[:tab_selected] = true if Utils.true_text?(ts)
            srr = attributes["showRuler"]
            @view[:show_ruler] = %w[1 true].include?(srr) unless srr.nil?
            soss = attributes["showOutlineSymbols"]
            @view[:show_outline_symbols] = %w[1 true].include?(soss) unless soss.nil?
            dgc = attributes["defaultGridColor"]
            @view[:default_grid_color] = %w[1 true].include?(dgc) unless dgc.nil?
            sws = attributes["showWhiteSpace"]
            @view[:show_white_space] = %w[1 true].include?(sws) unless sws.nil?
            vm = attributes["view"]
            @view[:view] = vm if vm
            tlc = attributes["topLeftCell"]
            @view[:top_left_cell] = tlc if tlc
            cid = attributes["colorId"]
            @view[:color_id] = cid.to_i if cid
            zs = attributes["zoomScale"]
            @view[:zoom_scale] = zs.to_i if zs
            zsn = attributes["zoomScaleNormal"]
            @view[:zoom_scale_normal] = zsn.to_i if zsn
            zssl = attributes["zoomScaleSheetLayoutView"]
            @view[:zoom_scale_sheet_layout_view] = zssl.to_i if zssl
            zspl = attributes["zoomScalePageLayoutView"]
            @view[:zoom_scale_page_layout_view] = zspl.to_i if zspl
          when "pane"
            return unless @inside_sheet_views

            ys = attributes["ySplit"]
            xs = attributes["xSplit"]
            # frozenSplit is a pane that was split before it was frozen, and is given in columns and rows, too.
            frozen = %w[frozen frozenSplit].include?(attributes["state"])
            tlc = attributes["topLeftCell"]
            ap = attributes["activePane"]
            col_val = xs ? xs.to_i : 0
            row_val = ys ? ys.to_i : 0
            p = if frozen
                  {
                    row: row_val,
                    column: col_val,
                    col: col_val,
                    top_left_cell: tlc,
                    state: Elements::Enums.from_xml(:pane_state, attributes["state"])
                  }
                else
                  {
                    row: row_val,
                    column: col_val,
                    col: col_val,
                    x_split: split_distance(xs),
                    y_split: split_distance(ys),
                    top_left_cell: tlc,
                    state: :split
                  }
                end
            p[:active_pane] = ap if ap
            @pane = p
          when "selection"
            return unless @inside_sheet_views

            ac = attributes["activeCell"]
            sq = attributes["sqref"]
            sel = { active_cell: ac, sqref: sq }
            pn = attributes["pane"]
            sel[:pane] = pn if pn
            acid = attributes["activeCellId"]
            sel[:active_cell_id] = acid.to_i if acid
            return unless ac || sq || pn || acid

            # A pane has one selection. A frozen or split sheet has one for each of its panes.
            @selections.reject! { |other| (other[:pane] || "topLeft") == (pn || "topLeft") }
            @selections << sel
          when "pivotSelection"
            return unless @inside_sheet_views

            ps = {}
            ps[:pane] = attributes["pane"] if attributes["pane"]
            %w[showHeader label data extendable].each do |b_attr|
              val = attributes[b_attr]
              ps[b_attr.gsub(/([A-Z])/, "_\\1").downcase.to_sym] = %w[1 true].include?(val) unless val.nil?
            end
            %w[count dimension start min max activeRow activeCol previousRow previousCol click].each do |i_attr|
              val = attributes[i_attr]
              ps[i_attr.gsub(/([A-Z])/, "_\\1").downcase.to_sym] = val.to_i if val
            end
            ps[:axis] = attributes["axis"] if attributes["axis"]
            rid = attributes["r:id"] || attributes["id"]
            ps[:r_id] = rid if rid
            @current_pivot_selection = ps
          when "pivotArea"
            return unless @current_pivot_selection

            pa = {}
            pa[:field] = attributes["field"].to_i if attributes["field"]
            pa[:type] = attributes["type"] if attributes["type"]
            %w[dataOnly labelOnly grandRow grandCol cacheIndex outline collapsedLevelsAreSubtotals].each do |b_attr|
              val = attributes[b_attr]
              pa[b_attr.gsub(/([A-Z])/, "_\\1").downcase.to_sym] = %w[1 true].include?(val) unless val.nil?
            end
            pa[:offset] = attributes["offset"] if attributes["offset"]
            pa[:axis] = attributes["axis"] if attributes["axis"]
            pa[:field_position] = attributes["fieldPosition"].to_i if attributes["fieldPosition"]
            @current_pivot_area = pa
          when "reference"
            return unless @current_pivot_area

            ref = {}
            ref[:field] = attributes["field"].to_i if attributes["field"]
            ref[:count] = attributes["count"].to_i if attributes["count"]
            %w[selected byPosition relative].each do |b_attr|
              val = attributes[b_attr]
              ref[b_attr.gsub(/([A-Z])/, "_\\1").downcase.to_sym] = %w[1 true].include?(val) unless val.nil?
            end
            @current_pivot_ref = ref
          when "x"
            (@current_pivot_ref[:values] ||= []) << attributes["v"].to_i if @current_pivot_ref && attributes["v"]
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "reference"
            (@current_pivot_area[:references] ||= []) << @current_pivot_ref if @current_pivot_area && @current_pivot_ref
            @current_pivot_ref = nil
          when "pivotArea"
            @current_pivot_selection[:pivot_area] = @current_pivot_area if @current_pivot_selection && @current_pivot_area
            @current_pivot_area = nil
          when "pivotSelection"
            @pivot_selections << @current_pivot_selection if @current_pivot_selection
            @current_pivot_selection = nil
          when "sheetViews"
            @inside_sheet_views = false
          end
        end

        private

        # The distance of a split, an xsd:double.
        #: (String? text) -> (Integer | Float)
        def split_distance(text)
          distance = text.to_f
          distance == distance.to_i ? distance.to_i : distance
        end

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <dataValidations> elements.
      class DataValidationsListener
        include REXML::SAX2Listener

        attr_reader :validations, :container_options

        def initialize
          @validations = []
          @container_options = {}
          @current_dv = nil
          @inside_formula1 = false
          @inside_formula2 = false
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "dataValidations"
            dp = attributes["disablePrompts"]
            @container_options[:disable_prompts] = true if %w[1 true].include?(dp)
            xw = attributes["xWindow"]
            @container_options[:x_window] = xw.to_i if xw
            yw = attributes["yWindow"]
            @container_options[:y_window] = yw.to_i if yw
          when "dataValidation"
            @current_dv = { sqref: attributes["sqref"] }
            @current_dv[:type] = attributes["type"] if attributes["type"]
            @current_dv[:operator] = attributes["operator"] if attributes["operator"]
            @current_dv[:error_style] = attributes["errorStyle"] if attributes["errorStyle"]
            @current_dv[:allow_blank] = true if Utils.true_text?(attributes["allowBlank"])
            @current_dv[:show_input_message] = true if Utils.true_text?(attributes["showInputMessage"])
            @current_dv[:show_error_message] = true if Utils.true_text?(attributes["showErrorMessage"])
            @current_dv[:error_title] = Utils.read_line_breaks(attributes["errorTitle"]) if attributes["errorTitle"]
            @current_dv[:error] = Utils.read_line_breaks(attributes["error"]) if attributes["error"]
            @current_dv[:prompt_title] = Utils.read_line_breaks(attributes["promptTitle"]) if attributes["promptTitle"]
            @current_dv[:prompt] = Utils.read_line_breaks(attributes["prompt"]) if attributes["prompt"]
            # A text that is not shown is told from one of a rule made without the flag, which is.
            @current_dv[:show_input_message] ||= false if @current_dv[:prompt] || @current_dv[:prompt_title]
            @current_dv[:show_error_message] ||= false if @current_dv[:error] || @current_dv[:error_title]
            @current_dv[:hide_drop_down] = true if Utils.true_text?(attributes["showDropDown"])
            @current_dv[:ime_mode] = attributes["imeMode"] if attributes["imeMode"]
          when "formula1"
            @inside_formula1 = true
            @text_buffer = +""
          when "formula2"
            @inside_formula2 = true
            @text_buffer = +""
          when "sqref"
            @inside_sqref = true
            @text_buffer = +""
          end
        end

        def characters(text)
          @text_buffer << text if @inside_formula1 || @inside_formula2 || @inside_sqref
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "formula1"
            @current_dv[:formula1] = @text_buffer.dup if @current_dv
            @inside_formula1 = false
          when "formula2"
            @current_dv[:formula2] = @text_buffer.dup if @current_dv
            @inside_formula2 = false
          when "sqref"
            @current_dv[:sqref] = @text_buffer.strip if @current_dv && (@current_dv[:sqref].nil? || @current_dv[:sqref].empty?)
            @inside_sqref = false
          when "dataValidation"
            @validations << @current_dv if @current_dv
            @current_dv = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing conditionalFormatting elements.
      class ConditionalFormattingListener
        include REXML::SAX2Listener

        attr_reader :rules

        def initialize
          @rules = []
          @current_sqref = nil
          @current_pivot = false
          @current_rule = nil
          @inside_formula = false
          @text_buffer = +""
          @cfvo_target = nil
          @color_target = nil
          @ext_lst_depth = 0
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          # An extLst holds elements of other namespaces whose names are the same without
          # the prefix, such as x14:conditionalFormatting and x14:cfRule for a data bar.
          # They are not rules of their own, so nothing inside an extLst is read.
          @ext_lst_depth += 1 if name == "extLst"
          return if @ext_lst_depth.positive?

          case name
          when "conditionalFormatting"
            @current_sqref = attributes["sqref"]
            @current_pivot = Utils.true_text?(attributes["pivot"])
          when "cfRule"
            @current_rule = { sqref: @current_sqref, type: attributes["type"] }
            @current_rule[:pivot] = true if @current_pivot
            @current_rule[:priority] = attributes["priority"].to_i if attributes["priority"]
            @current_rule[:operator] = attributes["operator"] if attributes["operator"]
            @current_rule[:dxf_id] = attributes["dxfId"].to_i if attributes["dxfId"]
            @current_rule[:stop_if_true] = true if Utils.true_text?(attributes["stopIfTrue"])
            @current_rule[:above_average] = false if Utils.false_text?(attributes["aboveAverage"])
            @current_rule[:equal_average] = true if Utils.true_text?(attributes["equalAverage"])
            @current_rule[:rank] = attributes["rank"].to_i if attributes["rank"]
            @current_rule[:percent] = true if Utils.true_text?(attributes["percent"])
            @current_rule[:bottom] = true if Utils.true_text?(attributes["bottom"])
            @current_rule[:text] = Utils.read_line_breaks(attributes["text"]) if attributes["text"]
            @current_rule[:time_period] = attributes["timePeriod"] if attributes["timePeriod"]
            sd = attributes["stdDev"]
            @current_rule[:std_dev] = sd.to_i if sd
          when "formula"
            @inside_formula = true
            @text_buffer = +""
          when "colorScale"
            @current_rule[:color_scale] = { cfvo: [], colors: [] } if @current_rule
            @cfvo_target = :color_scale
            @color_target = :color_scale
          when "dataBar"
            if @current_rule
              db = { cfvo: [] }
              db[:min_length] = attributes["minLength"].to_i if attributes["minLength"]
              db[:max_length] = attributes["maxLength"].to_i if attributes["maxLength"]
              sv = attributes["showValue"]
              db[:show_value] = %w[1 true].include?(sv) unless sv.nil?
              @current_rule[:data_bar] = db
            end
            @cfvo_target = :data_bar
            @color_target = :data_bar
          when "iconSet"
            if @current_rule
              # ECMA-376 gives the iconSet attribute the default 3TrafficLights1.
              is = { cfvo: [], icon_set: attributes["iconSet"] || "3TrafficLights1" }
              rv = attributes["reverse"]
              is[:reverse] = %w[1 true].include?(rv) unless rv.nil?
              pct = attributes["percent"]
              is[:percent] = %w[1 true].include?(pct) unless pct.nil?
              sv = attributes["showValue"]
              is[:show_value] = %w[1 true].include?(sv) unless sv.nil?
              @current_rule[:icon_set] = is
            end
            @cfvo_target = :icon_set
          when "cfvo"
            cfvo = { type: Elements::Enums.from_xml(:cfvo_type, attributes["type"]) }
            cfvo[:val] = attributes["val"] if attributes["val"]
            gte = attributes["gte"]
            cfvo[:gte] = %w[1 true].include?(gte) unless gte.nil?
            append_cfvo(cfvo)
          when "color"
            color = Utils.read_color(attributes)
            append_cf_color(color) if color
          end
        end

        def characters(text)
          @text_buffer << text if @inside_formula
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          if @ext_lst_depth.positive?
            @ext_lst_depth -= 1 if name == "extLst"
            return
          end

          case name
          when "formula"
            if @current_rule
              val = @text_buffer.dup
              (@current_rule[:formulas] ||= []) << val
            end
            @inside_formula = false
          when "cfRule"
            @rules << @current_rule if @current_rule
            @current_rule = nil
          when "conditionalFormatting"
            @current_sqref = nil
          when "colorScale", "dataBar", "iconSet"
            @cfvo_target = nil
            @color_target = nil
          end
        end

        private

        def append_cfvo(cfvo)
          return unless @current_rule && @cfvo_target

          container = @current_rule[@cfvo_target]
          container[:cfvo] << cfvo if container
        end

        def append_cf_color(color)
          return unless @current_rule && @color_target

          container = @current_rule[@color_target]
          if container.is_a?(Hash) && container.key?(:colors)
            container[:colors] << color
          elsif container.is_a?(Hash)
            container[:color] = color
          end
        end

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing print/page elements from worksheet XML.
      class PrintPageListener
        include REXML::SAX2Listener

        attr_reader :print_options, :page_margins, :page_setup, :header_footer, :row_breaks, :col_breaks, :column_breaks,
                    :legacy_drawing_hf_rid

        def initialize
          @print_options = {}
          @page_margins = nil
          @page_setup = {}
          @header_footer = {}
          @row_breaks = []
          @col_breaks = []
          @column_breaks = @col_breaks
          @legacy_drawing_hf_rid = nil
          @inside_header_footer = false
          @inside_row_breaks = false
          @inside_col_breaks = false
          @current_hf_field = nil
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "printOptions"
            @print_options[:grid_lines] = true if Utils.true_text?(attributes["gridLines"])
            @print_options[:headings] = true if Utils.true_text?(attributes["headings"])
            @print_options[:horizontal_centered] = true if Utils.true_text?(attributes["horizontalCentered"])
            @print_options[:vertical_centered] = true if Utils.true_text?(attributes["verticalCentered"])
            gls = attributes["gridLinesSet"]
            @print_options[:grid_lines_set] = !Utils.false_text?(gls) if gls
          when "pageMargins"
            m = {}
            %w[left right top bottom header footer].each do |k|
              v = attributes[k]
              m[k.to_sym] = v.to_f if v
            end
            @page_margins = m unless m.empty?
          when "pageSetup"
            o = attributes["orientation"]
            @page_setup[:orientation] = o if o
            ps = attributes["paperSize"]
            @page_setup[:paper_size] = ps.to_i if ps
            sc = attributes["scale"]
            # Some files have 0 in place of no scale.
            @page_setup[:scale] = sc.to_i if sc.to_i != 0
            ftw = attributes["fitToWidth"]
            @page_setup[:fit_to_width] = ftw.to_i if ftw
            fth = attributes["fitToHeight"]
            @page_setup[:fit_to_height] = fth.to_i if fth
            po = attributes["pageOrder"]
            @page_setup[:page_order] = po if po
            baw = attributes["blackAndWhite"]
            @page_setup[:black_and_white] = true if %w[1 true].include?(baw)
            dr = attributes["draft"]
            @page_setup[:draft] = true if %w[1 true].include?(dr)
            cc = attributes["cellComments"]
            @page_setup[:cell_comments] = cc if cc
            fpn = attributes["firstPageNumber"]
            @page_setup[:first_page_number] = fpn.to_i if fpn
            ufpn = attributes["useFirstPageNumber"]
            @page_setup[:use_first_page_number] = true if %w[1 true].include?(ufpn)
            hdpi = attributes["horizontalDpi"]
            @page_setup[:horizontal_dpi] = hdpi.to_i if hdpi
            vdpi = attributes["verticalDpi"]
            @page_setup[:vertical_dpi] = vdpi.to_i if vdpi
            cp = attributes["copies"]
            @page_setup[:copies] = cp.to_i if cp
            ph = attributes["paperHeight"]
            @page_setup[:paper_height] = ph if ph
            pw = attributes["paperWidth"]
            @page_setup[:paper_width] = pw if pw
            err = attributes["errors"]
            @page_setup[:cell_errors] = err if err
            upd = attributes["usePrinterDefaults"]
            @page_setup[:use_printer_defaults] = %w[1 true].include?(upd) unless upd.nil?
          when "headerFooter"
            @inside_header_footer = true
            df = attributes["differentFirst"]
            @header_footer[:different_first] = true if %w[1 true].include?(df)
            doe = attributes["differentOddEven"]
            @header_footer[:different_odd_even] = true if %w[1 true].include?(doe)
            swd = attributes["scaleWithDoc"]
            @header_footer[:scale_with_doc] = !%w[0 false].include?(swd) if swd
            awm = attributes["alignWithMargins"]
            @header_footer[:align_with_margins] = !%w[0 false].include?(awm) if awm
          when "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"
            if @inside_header_footer
              @current_hf_field = name
              @text_buffer = +""
            end
          when "rowBreaks"
            @inside_row_breaks = true
          when "colBreaks"
            @inside_col_breaks = true
          when "brk"
            id = attributes["id"]&.to_i
            if id
              brk = { id: id }
              mn = attributes["min"]
              brk[:min] = mn.to_i if mn
              mx = attributes["max"]
              brk[:max] = mx.to_i if mx
              # A break without the attribute is one that Excel placed, not the user.
              brk[:manual] = Utils.true_text?(attributes["man"])
              brk[:pivot_table] = true if %w[1 true].include?(attributes["pt"])
              @row_breaks << brk if @inside_row_breaks
              @col_breaks << brk if @inside_col_breaks
            end
          when "legacyDrawingHF"
            @legacy_drawing_hf_rid = attributes["r:id"] || attributes["id"]
          end
        end

        def characters(text)
          @text_buffer << text if @current_hf_field
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "headerFooter"
            @inside_header_footer = false
          when "oddHeader"
            @header_footer[:odd_header] = @text_buffer.dup if @current_hf_field == "oddHeader"
            @current_hf_field = nil
          when "oddFooter"
            @header_footer[:odd_footer] = @text_buffer.dup if @current_hf_field == "oddFooter"
            @current_hf_field = nil
          when "evenHeader"
            @header_footer[:even_header] = @text_buffer.dup if @current_hf_field == "evenHeader"
            @current_hf_field = nil
          when "evenFooter"
            @header_footer[:even_footer] = @text_buffer.dup if @current_hf_field == "evenFooter"
            @current_hf_field = nil
          when "firstHeader"
            @header_footer[:first_header] = @text_buffer.dup if @current_hf_field == "firstHeader"
            @current_hf_field = nil
          when "firstFooter"
            @header_footer[:first_footer] = @text_buffer.dup if @current_hf_field == "firstFooter"
            @current_hf_field = nil
          when "rowBreaks"
            @inside_row_breaks = false
          when "colBreaks"
            @inside_col_breaks = false
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing table XML.
      class TableListener
        include REXML::SAX2Listener

        attr_reader :table

        def initialize
          @table = nil
          @columns = []
          @current_column = nil
          @inside_calc_formula = false
          @inside_totals_formula = false
          @text_buffer = +""
          @ext_lst_depth = 0
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          # The extension with the alternative text of a table is an x14:table of its own.
          @ext_lst_depth += 1 if name == "extLst"
          return if @ext_lst_depth.positive?

          case name
          when "table"
            @table = {
              id: attributes["id"]&.to_i,
              name: attributes["name"],
              display_name: attributes["displayName"],
              ref: attributes["ref"]
            }
            trc = attributes["totalsRowCount"]
            @table[:totals_row_count] = trc.to_i if trc
            trs = attributes["totalsRowShown"]
            @table[:totals_row_shown] = %w[1 true].include?(trs) unless trs.nil?
            # The flag tells whether the table has ever shown the row. Without a number it has none now.
            @table[:totals_row_count] ||= 0 if @table[:totals_row_shown]
            hrc = attributes["headerRowCount"]
            @table[:header_row_count] = hrc.to_i if hrc
            @table[:published] = true if Utils.true_text?(attributes["published"])
            @table[:comment] = attributes["comment"] if attributes["comment"]
            @table[:insert_row] = true if Utils.true_text?(attributes["insertRow"])
            @table[:insert_row_shift] = true if Utils.true_text?(attributes["insertRowShift"])
            hrd = attributes["headerRowDxfId"]
            @table[:header_row_dxf_id] = hrd.to_i if hrd
            dd = attributes["dataDxfId"]
            @table[:data_dxf_id] = dd.to_i if dd
            trd = attributes["totalsRowDxfId"]
            @table[:totals_row_dxf_id] = trd.to_i if trd
            hrbd = attributes["headerRowBorderDxfId"]
            @table[:header_row_border_dxf_id] = hrbd.to_i if hrbd
            tbd = attributes["tableBorderDxfId"]
            @table[:table_border_dxf_id] = tbd.to_i if tbd
            trbd = attributes["totalsRowBorderDxfId"]
            @table[:totals_row_border_dxf_id] = trbd.to_i if trbd
            @table[:header_row_cell_style] = attributes["headerRowCellStyle"] if attributes["headerRowCellStyle"]
            @table[:data_cell_style] = attributes["dataCellStyle"] if attributes["dataCellStyle"]
            @table[:totals_row_cell_style] = attributes["totalsRowCellStyle"] if attributes["totalsRowCellStyle"]
            cid = attributes["connectionId"]
            @table[:connection_id] = cid.to_i if cid
            @table[:table_type] = attributes["tableType"] if attributes["tableType"]
          when "autoFilter"
            @table[:auto_filter] = { ref: attributes["ref"] } if @table && attributes["ref"]
          when "tableColumn"
            col = { name: Utils.read_line_breaks(attributes["name"]) }
            col_id = attributes["id"]
            col[:id] = col_id.to_i if col_id
            col[:unique_name] = attributes["uniqueName"] if attributes["uniqueName"]
            trf = attributes["totalsRowFunction"]
            col[:totals_row_function] = trf if trf
            trl = attributes["totalsRowLabel"]
            col[:totals_row_label] = trl if trl
            dd = attributes["dataDxfId"]
            col[:data_dxf_id] = dd.to_i if dd
            td = attributes["totalsRowDxfId"]
            col[:totals_row_dxf_id] = td.to_i if td
            hd = attributes["headerRowDxfId"]
            col[:header_row_dxf_id] = hd.to_i if hd
            dcs = attributes["dataCellStyle"]
            col[:data_cell_style] = dcs if dcs
            col[:header_row_cell_style] = attributes["headerRowCellStyle"] if attributes["headerRowCellStyle"]
            col[:totals_row_cell_style] = attributes["totalsRowCellStyle"] if attributes["totalsRowCellStyle"]
            @current_column = col
          when "calculatedColumnFormula"
            @inside_calc_formula = true
            @text_buffer = +""
          when "totalsRowFormula"
            @inside_totals_formula = true
            @text_buffer = +""
          when "tableStyleInfo"
            if @table
              si = {}
              si[:name] = attributes["name"] if attributes["name"]
              sfc = attributes["showFirstColumn"]
              si[:show_first_column] = Utils.true_text?(sfc) unless sfc.nil?
              slc = attributes["showLastColumn"]
              si[:show_last_column] = Utils.true_text?(slc) unless slc.nil?
              srs = attributes["showRowStripes"]
              si[:show_row_stripes] = Utils.true_text?(srs) unless srs.nil?
              scs = attributes["showColumnStripes"]
              si[:show_column_stripes] = Utils.true_text?(scs) unless scs.nil?
              @table[:style] = si
            end
          end
        end

        def characters(text)
          @text_buffer << text if @inside_calc_formula || @inside_totals_formula
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          @ext_lst_depth -= 1 if name == "extLst"
          return if @ext_lst_depth.positive?

          case name
          when "calculatedColumnFormula"
            if @current_column
              val = @text_buffer.dup
              @current_column[:calculated_column_formula] = val
              @current_column[:data_formula] = val
            end
            @inside_calc_formula = false
          when "totalsRowFormula"
            @current_column[:totals_row_formula] = @text_buffer.dup if @current_column
            @inside_totals_formula = false
          when "tableColumn"
            @columns << @current_column if @current_column
            @current_column = nil
          when "table"
            @table[:columns] = @columns if @table
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing calcChain.xml.
      class CalcChainListener
        include REXML::SAX2Listener

        attr_reader :entries

        def initialize
          @entries = []
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "c"

          entry = {}
          entry[:ref] = attributes["r"] if attributes["r"]
          i = attributes["i"]
          entry[:sheet_id] = i.to_i if i
          @entries << entry
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing pivotTable XML.
      class PivotTableListener
        include REXML::SAX2Listener

        attr_reader :pivot_table

        def initialize
          @pivot_table = nil
          @fields = []
          @row_fields = []
          @col_fields = []
          @data_fields = []
          @inside_row_fields = false
          @inside_col_fields = false
          @inside_data_fields = false
          @inside_pivot_field = false
          @inside_items = false
          @current_items = []
          @definition_depth = 0
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "pivotTableDefinition"
            # Excel 2010 and later also write an x14:pivotTableDefinition inside extLst;
            # only the outermost element describes the pivot table.
            @definition_depth += 1
            return if @definition_depth > 1

            @pivot_table = {
              name: Utils.read_line_breaks(attributes["name"]),
              cache_id: attributes["cacheId"]&.to_i
            }
            @pivot_table[:data_caption] = Utils.read_line_breaks(attributes["dataCaption"]) if attributes["dataCaption"]
            @pivot_table[:data_on_rows] = Utils.true_text?(attributes["dataOnRows"]) if attributes["dataOnRows"]
            @pivot_table[:row_grand_totals] = !Utils.false_text?(attributes["rowGrandTotals"]) if attributes["rowGrandTotals"]
            if attributes["colGrandTotals"]
              cgt = !Utils.false_text?(attributes["colGrandTotals"])
              @pivot_table[:column_grand_totals] = cgt
              @pivot_table[:col_grand_totals] = cgt
            end
            @pivot_table[:compact] = !Utils.false_text?(attributes["compact"]) if attributes["compact"]
            @pivot_table[:outline] = !Utils.false_text?(attributes["outline"]) if attributes["outline"]
            @pivot_table[:outline_data] = Utils.true_text?(attributes["outlineData"]) if attributes["outlineData"]
            @pivot_table[:compact_data] = !Utils.false_text?(attributes["compactData"]) if attributes["compactData"]
            @pivot_table[:show_headers] = !Utils.false_text?(attributes["showHeaders"]) if attributes["showHeaders"]
            @pivot_table[:show_multiple_label] = !Utils.false_text?(attributes["showMultipleLabel"]) if attributes["showMultipleLabel"]
            @pivot_table[:show_data_drop_down] = !Utils.false_text?(attributes["showDataDropDown"]) if attributes["showDataDropDown"]
            @pivot_table[:grand_total_caption] = attributes["grandTotalCaption"] if attributes["grandTotalCaption"]
            @pivot_table[:error_caption] = attributes["errorCaption"] if attributes["errorCaption"]
            @pivot_table[:show_error] = Utils.true_text?(attributes["showError"]) if attributes["showError"]
            @pivot_table[:missing_caption] = attributes["missingCaption"] if attributes["missingCaption"]
            @pivot_table[:show_missing] = !Utils.false_text?(attributes["showMissing"]) if attributes["showMissing"]
            @pivot_table[:tag] = attributes["tag"] if attributes["tag"]
            @pivot_table[:indent] = attributes["indent"]&.to_i if attributes["indent"]
            @pivot_table[:published] = Utils.true_text?(attributes["published"]) if attributes["published"]
            @pivot_table[:edit_data] = Utils.true_text?(attributes["editData"]) if attributes["editData"]
            @pivot_table[:disable_field_list] = Utils.true_text?(attributes["disableFieldList"]) if attributes["disableFieldList"]
            @pivot_table[:visual_totals] = !Utils.false_text?(attributes["visualTotals"]) if attributes["visualTotals"]
            @pivot_table[:print_drill] = Utils.true_text?(attributes["printDrill"]) if attributes["printDrill"]
            @pivot_table[:created_version] = attributes["createdVersion"]&.to_i if attributes["createdVersion"]
            @pivot_table[:updated_version] = attributes["updatedVersion"]&.to_i if attributes["updatedVersion"]
            @pivot_table[:min_refreshable_version] = attributes["minRefreshableVersion"]&.to_i if attributes["minRefreshableVersion"]
            %w[applyNumberFormats applyBorderFormats applyFontFormats
               applyPatternFormats applyAlignmentFormats applyWidthHeightFormats].each do |attr|
              next if attributes[attr].nil?

              key = attr.gsub(/[A-Z]/) { |m| "_#{m.downcase}" }.to_sym
              @pivot_table[key] = %w[1 true].include?(attributes[attr])
            end
            mff = attributes["multipleFieldFilters"]
            @pivot_table[:multiple_field_filters] = !Utils.false_text?(mff) unless mff.nil?
            sdr = attributes["showDrill"]
            @pivot_table[:show_drill] = !Utils.false_text?(sdr) unless sdr.nil?
            sdt = attributes["showDataTips"]
            @pivot_table[:show_data_tips] = !Utils.false_text?(sdt) unless sdt.nil?
            edr = attributes["enableDrill"]
            @pivot_table[:enable_drill] = !Utils.false_text?(edr) unless edr.nil?
            smpt = attributes["showMemberPropertyTips"]
            @pivot_table[:show_member_property_tips] = !Utils.false_text?(smpt) unless smpt.nil?
            ipt = attributes["itemPrintTitles"]
            @pivot_table[:item_print_titles] = Utils.true_text?(ipt) unless ipt.nil?
            fpt = attributes["fieldPrintTitles"]
            @pivot_table[:field_print_titles] = Utils.true_text?(fpt) unless fpt.nil?
            pf = attributes["preserveFormatting"]
            @pivot_table[:preserve_formatting] = !Utils.false_text?(pf) unless pf.nil?
            potd = attributes["pageOverThenDown"]
            @pivot_table[:page_over_then_down] = Utils.true_text?(potd) unless potd.nil?
            pw = attributes["pageWrap"]
            @pivot_table[:page_wrap] = pw.to_i if pw
          when "location"
            @pivot_table[:ref] = attributes["ref"] if @pivot_table
            { "firstHeaderRow" => :first_header_row, "firstDataRow" => :first_data_row, "firstDataCol" => :first_data_col }.each do |attr, key|
              @pivot_table[key] = attributes[attr].to_i if @pivot_table && attributes[attr]
            end
            @pivot_table[:row_page_count] = attributes["rowPageCount"]&.to_i if attributes["rowPageCount"]
            if attributes["colPageCount"]
              cpc = attributes["colPageCount"].to_i
              @pivot_table[:column_page_count] = cpc
              @pivot_table[:col_page_count] = cpc
            end
          when "pivotField"
            @inside_pivot_field = true
            @current_field = {}
            @current_field[:axis] = attributes["axis"] if attributes["axis"]
            @current_field[:data_field] = true if Utils.true_text?(attributes["dataField"])
            @current_field[:name] = Utils.read_line_breaks(attributes["name"]) if attributes["name"]
            @current_field[:show_all] = !Utils.false_text?(attributes["showAll"]) if attributes["showAll"]
            @current_field[:compact] = !Utils.false_text?(attributes["compact"]) if attributes["compact"]
            @current_field[:outline] = !Utils.false_text?(attributes["outline"]) if attributes["outline"]
            @current_field[:subtotal_top] = !Utils.false_text?(attributes["subtotalTop"]) if attributes["subtotalTop"]
            @current_field[:num_fmt_id] = attributes["numFmtId"]&.to_i if attributes["numFmtId"]
            @current_field[:sort_type] = attributes["sortType"] if attributes["sortType"]
            ds = attributes["defaultSubtotal"]
            @current_field[:default_subtotal] = !Utils.false_text?(ds) unless ds.nil?
            @current_field[:insert_blank_row] = true if Utils.true_text?(attributes["insertBlankRow"])
            @current_field[:insert_page_break] = true if Utils.true_text?(attributes["insertPageBreak"])
            @current_field[:include_new_items_in_filter] = true if Utils.true_text?(attributes["includeNewItemsInFilter"])
            @current_items = []
          when "items"
            @inside_items = true if @inside_pivot_field
          when "item"
            if @inside_items
              item_type = attributes["t"]
              item_x = attributes["x"]&.to_i
              @current_items << { x: item_x, t: item_type } if item_type || item_x
            end
          when "rowFields"
            @inside_row_fields = true
          when "colFields"
            @inside_col_fields = true
          when "dataFields"
            @inside_data_fields = true
          when "field"
            idx = attributes["x"]&.to_i
            @row_fields << idx if @inside_row_fields && idx
            @col_fields << idx if @inside_col_fields && idx
          when "dataField"
            if @inside_data_fields
              df = {
                name: Utils.read_line_breaks(attributes["name"]),
                field: attributes["fld"]&.to_i,
                subtotal: Elements::Enums.from_xml(:data_consolidate_function, attributes["subtotal"] || "sum")
              }
              df[:show_data_as] = attributes["showDataAs"] if attributes["showDataAs"]
              df[:base_field] = attributes["baseField"]&.to_i if attributes["baseField"]
              df[:base_item] = attributes["baseItem"]&.to_i if attributes["baseItem"]
              df[:num_fmt_id] = attributes["numFmtId"]&.to_i if attributes["numFmtId"]
              @data_fields << df
            end
          when "pivotTableStyleInfo"
            if @pivot_table
              psi = {}
              psi[:name] = attributes["name"] if attributes["name"]
              srh = attributes["showRowHeaders"]
              psi[:show_row_headers] = Utils.true_text?(srh) unless srh.nil?
              sch = attributes["showColHeaders"]
              unless sch.nil?
                val = Utils.true_text?(sch)
                psi[:show_column_headers] = val
                psi[:show_col_headers] = val
              end
              srs = attributes["showRowStripes"]
              psi[:show_row_stripes] = Utils.true_text?(srs) unless srs.nil?
              scs = attributes["showColStripes"]
              unless scs.nil?
                val = Utils.true_text?(scs)
                psi[:show_column_stripes] = val
                psi[:show_col_stripes] = val
              end
              slc = attributes["showLastColumn"]
              psi[:show_last_column] = Utils.true_text?(slc) unless slc.nil?
              @pivot_table[:pivot_table_style] = psi
            end
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "pivotField"
            @current_field[:items] = @current_items unless @current_items.empty?
            @fields << @current_field
            @inside_pivot_field = false
          when "items"
            @inside_items = false
          when "pivotTableDefinition"
            @definition_depth -= 1
            if @pivot_table && @definition_depth.zero?
              @pivot_table[:fields] = @fields
              @pivot_table[:row_fields] = @row_fields
              @pivot_table[:column_fields] = @col_fields
              @pivot_table[:col_fields] = @col_fields
              @pivot_table[:data_fields] = @data_fields
            end
          when "rowFields"
            @inside_row_fields = false
          when "colFields"
            @inside_col_fields = false
          when "dataFields"
            @inside_data_fields = false
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing pivotCacheDefinition XML.
      class PivotCacheDefinitionListener
        include REXML::SAX2Listener

        attr_reader :cache_definition

        def initialize
          @cache_definition = {}
          @fields = []
          @current_field = nil
          @current_shared_items = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "pivotCacheDefinition"
            sd = attributes["saveData"]
            @cache_definition[:save_data] = !Utils.false_text?(sd) unless sd.nil?
            er = attributes["enableRefresh"]
            @cache_definition[:enable_refresh] = !Utils.false_text?(er) unless er.nil?
            @cache_definition[:refreshed_by] = attributes["refreshedBy"] if attributes["refreshedBy"]
            @cache_definition[:refreshed_version] = attributes["refreshedVersion"]&.to_i if attributes["refreshedVersion"]
            @cache_definition[:created_version] = attributes["createdVersion"]&.to_i if attributes["createdVersion"]
            @cache_definition[:record_count] = attributes["recordCount"]&.to_i if attributes["recordCount"]
            om = attributes["optimizeMemory"]
            @cache_definition[:optimize_memory] = Utils.true_text?(om) unless om.nil?
          when "cacheSource"
            @cache_definition[:source_type] = attributes["type"] if attributes["type"]
          when "worksheetSource"
            @cache_definition[:source_ref] = attributes["ref"] if attributes["ref"]
            @cache_definition[:source_sheet] = attributes["sheet"] if attributes["sheet"]
            @cache_definition[:source_name] = attributes["name"] if attributes["name"]
          when "cacheField"
            @current_field = {}
            @current_field[:name] = Utils.read_line_breaks(attributes["name"]) if attributes["name"]
            @current_field[:num_fmt_id] = attributes["numFmtId"]&.to_i if attributes["numFmtId"]
            @current_field[:caption] = Utils.read_line_breaks(attributes["caption"]) if attributes["caption"]
            @current_field[:formula] = attributes["formula"] if attributes["formula"]
          when "sharedItems"
            @current_shared_items = [] if @current_field
          when "d"
            @current_shared_items << shared_date(attributes["v"]) if @current_shared_items && attributes["v"]
          when "s", "e"
            @current_shared_items << Utils.read_line_breaks(attributes["v"]) if @current_shared_items && attributes["v"]
          when "n"
            @current_shared_items << attributes["v"]&.to_f if @current_shared_items && attributes["v"]
          when "b"
            @current_shared_items << Utils.true_text?(attributes["v"]) if @current_shared_items
          when "m"
            @current_shared_items << nil if @current_shared_items
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "sharedItems"
            @current_field[:shared_items] = @current_shared_items if @current_field && @current_shared_items && !@current_shared_items.empty?
            @current_shared_items = nil
          when "cacheField"
            if @current_field
              @fields << @current_field
              @current_field = nil
            end
          end
        end

        def characters(_text); end

        def end_document
          @cache_definition[:fields] = @fields unless @fields.empty?
        end

        private

        # Returns the Date or the Time of an item, as a cell with it has, or the text if it is none.
        def shared_date(text)
          numbers = text.match(/\A(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d))?/)&.captures&.map(&:to_i)
          return text unless numbers && Date.valid_date?(*numbers.first(3)) && numbers[3] < 24 && numbers[4] < 60 && numbers[5] < 60

          numbers.last(3).all?(&:zero?) ? Date.new(*numbers.first(3)) : Time.utc(*numbers).freeze
        end

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing pivotCacheRecords XML.
      class PivotCacheRecordsListener
        include REXML::SAX2Listener

        attr_reader :records

        def initialize
          @records = []
          @current_record = nil
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "r"
            @current_record = []
          when "x"
            @current_record << { x: attributes["v"]&.to_i } if @current_record
          when "s", "d", "e"
            @current_record << attributes["v"] if @current_record && attributes["v"]
          when "n"
            @current_record << attributes["v"]&.to_f if @current_record && attributes["v"]
          when "b"
            @current_record << Utils.true_text?(attributes["v"]) if @current_record
          when "m"
            @current_record << nil if @current_record
          end
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          return unless name == "r" && @current_record

          @records << @current_record
          @current_record = nil
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing externalLink XML.
      class ExternalLinkListener
        include REXML::SAX2Listener

        attr_reader :sheet_names

        def initialize
          @sheet_names = []
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "sheetName"

          @sheet_names << attributes["val"] if attributes["val"]
        end

        def end_element(_uri, _local_name, _qname); end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <personList> element in xl/persons/person.xml.
      class PersonListListener
        include REXML::SAX2Listener

        attr_reader :persons

        def initialize
          @persons = []
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          return unless name == "person"

          @persons << {
            id: attributes["id"],
            display_name: attributes["displayName"],
            user_id: attributes["userId"],
            provider_id: attributes["providerId"]
          }.compact
        end

        def end_element(_uri, _local_name, _qname); end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <ThreadedComments> element in xl/threadedComments/threadedComment{N}.xml.
      class ThreadedCommentsListener
        include REXML::SAX2Listener

        attr_reader :threaded_comments

        def initialize
          @threaded_comments = []
          @current_comment = nil
          @inside_text = false
          @text_buffer = +""
        end

        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "threadedComment"
            timestamp = attributes["dT"] || attributes["dt"]
            @current_comment = {
              ref: attributes["ref"],
              dt: timestamp,
              created_at: timestamp,
              person_id: attributes["personId"],
              author_id: attributes["personId"],
              id: attributes["id"]
            }.compact
            @current_comment[:parent_id] = attributes["parentId"] if attributes["parentId"]
            if attributes.key?("done")
              @current_comment[:done] = %w[1 true].include?(attributes["done"])
              @current_comment[:resolved] = @current_comment[:done]
            end
          when "text"
            if @current_comment
              @inside_text = true
              @text_buffer = +""
            end
          end
        end

        def characters(text)
          @text_buffer << text if @inside_text
        end

        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "text"
            if @current_comment && @inside_text
              @current_comment[:text] = @text_buffer.dup
              @inside_text = false
            end
          when "threadedComment"
            @threaded_comments << @current_comment if @current_comment
            @current_comment = nil
          end
        end

        private

        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing <x14:sparklineGroups> and child <x14:sparklineGroup> elements.
      class SparklineGroupsListener
        include REXML::SAX2Listener

        COLOR_TAG_MAP = {
          "colorSeries" => :color_series,
          "colorNegative" => :color_negative,
          "colorAxis" => :color_axis,
          "colorMarkers" => :color_markers,
          "colorFirst" => :color_first,
          "colorLast" => :color_last,
          "colorHigh" => :color_high,
          "colorLow" => :color_low
        }.freeze
        FLAGS = {
          "markers" => :markers, "high" => :high, "low" => :low, "first" => :first, "last" => :last, "negative" => :negative,
          "displayXAxis" => :display_x_axis, "displayHidden" => :display_hidden, "rightToLeft" => :right_to_left
        }.freeze
        private_constant :FLAGS

        # @return [Array<Hash[Symbol, untyped]>]
        attr_reader :groups #: Array[Hash[Symbol, untyped]]
        alias sparkline_groups groups

        #: () -> void
        def initialize
          @groups = []
          @current_group = nil
          @current_sparkline = nil
          @inside_f = false
          @inside_sqref = false
          @text_buffer = +""
        end

        #: (untyped _uri, String? local_name, String? qname, Hash[String, String] attributes) -> void
        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "sparklineGroup"
            disp = attributes["displayEmptyCellsAs"]
            max_attr = attributes["manualMax"]
            min_attr = attributes["manualMin"]
            lw_attr = attributes["lineWeight"]
            max = parse_numeric(max_attr)
            min = parse_numeric(min_attr)
            line_weight = parse_numeric(lw_attr)

            @current_group = {
              type: attributes["type"] || "line",
              display_empty: disp,
              display_empty_cells_as: disp,
              max: max,
              manual_max: max,
              min: min,
              manual_min: min,
              line_weight: line_weight,
              sparklines: []
            }
            @current_group.merge!({ min_axis_type: attributes["minAxisType"], max_axis_type: attributes["maxAxisType"] }.compact)
            FLAGS.each { |attr_name, key| @current_group[key] = Utils.true_text?(attributes[attr_name]) if attributes.key?(attr_name) }
          when "colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"
            if @current_group
              color = parse_color(attributes)
              key = COLOR_TAG_MAP[name]
              @current_group[key] = color if color && key
            end
          when "sparkline"
            @current_sparkline = {}
          when "f"
            if @current_sparkline
              @inside_f = true
              @text_buffer = +""
            end
          when "sqref"
            if @current_sparkline
              @inside_sqref = true
              @text_buffer = +""
            end
          end
        end

        #: (String text) -> void
        def characters(text)
          @text_buffer << text if @inside_f || @inside_sqref
        end

        #: (untyped _uri, String? local_name, String? qname) -> void
        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "f"
            if @current_sparkline && @inside_f
              val = @text_buffer.strip
              @current_sparkline[:data_ref] = val
              @current_sparkline[:formula] = val
              @inside_f = false
            end
          when "sqref"
            if @current_sparkline && @inside_sqref
              val = @text_buffer.strip
              @current_sparkline[:location_ref] = val
              @current_sparkline[:sqref] = val
              @inside_sqref = false
            end
          when "sparkline"
            if @current_group && @current_sparkline
              @current_group[:sparklines] << @current_sparkline
              @current_sparkline = nil
            end
          when "sparklineGroup"
            if @current_group
              @groups << @current_group
              @current_group = nil
            end
          end
        end

        private

        #: (String? str) -> (Integer | Float | nil)
        def parse_numeric(str)
          return nil if str.nil? || str.empty?

          str.match?(/[.eE]/) ? str.to_f : str.to_i
        end

        #: (Hash[String, String] attributes) -> (Elements::Color | nil)
        def parse_color(attributes)
          Utils.read_color(attributes)
        end

        #: (String? local_name, String? qname) -> String
        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end

      # SAX2 listener for parsing VML drawings of header and footer images (<v:shape> and <v:imagedata>).
      class VmlHeaderFooterListener
        include REXML::SAX2Listener

        # How many points each unit of a VML style is.
        POINTS = { "pt" => 1.0, "px" => 0.75, "in" => 72.0, "pc" => 12.0, "cm" => 72 / 2.54, "mm" => 72 / 25.4 }.freeze
        private_constant :POINTS

        # @return [Array<Hash[Symbol, untyped]>]
        attr_reader :shapes #: Array[Hash[Symbol, untyped]]

        #: () -> void
        def initialize
          @shapes = []
          @current_shape = nil
        end

        #: (untyped _uri, String? local_name, String? qname, Hash[String, String] attributes) -> void
        def start_element(_uri, local_name, qname, attributes)
          name = element_name(local_name, qname)
          case name
          when "shape"
            @current_shape = { id: attributes["id"], **style_size(attributes["style"].to_s) }
          when "imagedata"
            if @current_shape
              rel_id = attributes["o:relid"] || attributes["relid"] || attributes["r:id"] ||
                       attributes.find { |k, _| k.to_s.end_with?(":relid") }&.last ||
                       attributes.find { |k, _| k.to_s.end_with?(":id") }&.last
              title = attributes["o:title"] || attributes["title"] ||
                      attributes.find { |k, _| k.to_s.end_with?(":title") }&.last
              @current_shape[:rel_id] = rel_id
              @current_shape[:title] = title if title
            end
          end
        end

        #: (untyped _uri, String? local_name, String? qname) -> void
        def end_element(_uri, local_name, qname)
          name = element_name(local_name, qname)
          case name
          when "shape"
            @shapes << @current_shape if @current_shape && @current_shape[:rel_id]
            @current_shape = nil
          end
        end

        private

        # Returns the width and the height of a VML style in points.
        #: (String style) -> Hash[Symbol, Float]
        def style_size(style)
          sizes = style.split(";").filter_map do |part|
            name, text = part.split(":", 2).map(&:strip)
            number, unit = text&.match(/\A(\d{1,9}(?:\.\d{1,9})?|\.\d{1,9})(#{POINTS.keys.join("|")})\z/o)&.captures
            [name.to_sym, (number.to_f * POINTS.fetch(unit)).round(2)] if number && %w[width height].include?(name)
          end
          sizes.to_h.select { |_, points| points.positive? }
        end

        #: (String? local_name, String? qname) -> String
        def element_name(local_name, qname)
          if local_name.nil? || local_name.empty?
            qname.to_s.split(":").last
          else
            local_name
          end
        end
      end
    end
  end
end
