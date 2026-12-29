# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    class Writer
      # Mixin containing Table, PivotTable, Document Properties, and External Link XML generation logic.
      module FeaturesXml
        # : (untyped pivot_table, untyped cache_id) -> untyped
        def generate_pivot_table_xml(pivot_table, cache_id)
          data_caption = pivot_table[:data_caption] || (pivot_table[:data_fields].first ? pivot_table[:data_fields].first[:name] : "Values")
          anf = pivot_table.fetch(:apply_number_formats, false)
          abf = pivot_table.fetch(:apply_border_formats, false)
          aff = pivot_table.fetch(:apply_font_formats, false)
          apf = pivot_table.fetch(:apply_pattern_formats, false)
          aaf = pivot_table.fetch(:apply_alignment_formats, false)
          awf = pivot_table.fetch(:apply_width_height_formats, true)

          pt_attrs = {
            xmlns: SSML_NS,
            name: pivot_table[:name] || "",
            cacheId: cache_id || "",
            dataCaption: data_caption || "",
            grandTotalCaption: pivot_table[:grand_total_caption],
            errorCaption: pivot_table[:error_caption],
            showError: pivot_table[:show_error] ? 1 : nil,
            missingCaption: pivot_table[:missing_caption],
            showMissing: pivot_table[:show_missing] == false ? 0 : nil,
            tag: pivot_table[:tag],
            dataOnRows: pivot_table[:data_on_rows] ? 1 : 0,
            rowGrandTotals: pivot_table[:row_grand_totals] == false ? 0 : nil,
            colGrandTotals: pivot_table[:col_grand_totals] == false ? 0 : nil,
            compact: pivot_table[:compact] == false ? 0 : nil,
            outline: pivot_table[:outline] == false ? 0 : nil,
            outlineData: pivot_table[:outline_data] ? 1 : nil,
            compactData: pivot_table[:compact_data] == false ? 0 : nil,
            showHeaders: pivot_table[:show_headers] == false ? 0 : nil,
            showMultipleLabel: pivot_table[:show_multiple_label] == false ? 0 : nil,
            showDataDropDown: pivot_table[:show_data_drop_down] == false ? 0 : nil,
            indent: pivot_table[:indent],
            published: pivot_table[:published] ? 1 : nil,
            editData: pivot_table[:edit_data] ? 1 : nil,
            disableFieldList: pivot_table[:disable_field_list] ? 1 : nil,
            visualTotals: pivot_table[:visual_totals] == false ? 0 : nil,
            printDrill: pivot_table[:print_drill] ? 1 : nil,
            createdVersion: pivot_table[:created_version],
            updatedVersion: pivot_table[:updated_version],
            minRefreshableVersion: pivot_table[:min_refreshable_version],
            applyNumberFormats: anf ? 1 : 0,
            applyBorderFormats: abf ? 1 : 0,
            applyFontFormats: aff ? 1 : 0,
            applyPatternFormats: apf ? 1 : 0,
            applyAlignmentFormats: aaf ? 1 : 0,
            applyWidthHeightFormats: awf ? 1 : 0,
            multipleFieldFilters: pivot_table[:multiple_field_filters] == false ? 0 : nil,
            showDrill: pivot_table[:show_drill] == false ? 0 : nil,
            showDataTips: pivot_table[:show_data_tips] == false ? 0 : nil,
            enableDrill: pivot_table[:enable_drill] == false ? 0 : nil,
            showMemberPropertyTips: pivot_table[:show_member_property_tips] == false ? 0 : nil,
            itemPrintTitles: pivot_table[:item_print_titles] ? 1 : nil,
            fieldPrintTitles: pivot_table[:field_print_titles] ? 1 : nil,
            preserveFormatting: pivot_table[:preserve_formatting] == false ? 0 : nil,
            pageOverThenDown: pivot_table[:page_over_then_down] ? 1 : nil,
            pageWrap: pivot_table[:page_wrap]
          }

          field_count = pivot_field_count(pivot_table)

          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("pivotTableDefinition", pt_attrs) do
              xml.empty_tag("location", {
                              ref: pivot_table[:dest_ref] || "",
                              firstHeaderRow: pivot_table[:first_header_row] || 1,
                              firstDataRow: pivot_table[:first_data_row] || 1,
                              firstDataCol: pivot_table[:first_data_col] || 1,
                              rowPageCount: pivot_table[:row_page_count],
                              colPageCount: pivot_table[:col_page_count]
                            })
              xml.tag("pivotFields", { count: field_count }) do
                field_count.times do |fi|
                  axis_val = if pivot_table[:row_fields].include?(fi)
                               "axisRow"
                             elsif pivot_table[:col_fields].include?(fi)
                               "axisCol"
                             end
                  fa = pivot_table[:field_attrs] && pivot_table[:field_attrs][fi]
                  is_data_field = pivot_table[:data_fields].any? do |df|
                    field_index = df[:field].nil? ? df[:fld] : df[:field]
                    field_index == fi
                  end
                  pf_attrs = {
                    axis: axis_val,
                    dataField: is_data_field ? 1 : nil,
                    compact: xml_bool_attr(fa&.[](:compact)),
                    outline: xml_bool_attr(fa&.[](:outline)),
                    subtotalTop: xml_bool_attr(fa&.[](:subtotal_top)),
                    showAll: fa && fa[:show_all] == true ? "1" : "0",
                    numFmtId: fa && fa[:number_format_id] ? fa[:number_format_id] : nil,
                    sortType: fa && fa[:sort_type] ? fa[:sort_type] : nil,
                    defaultSubtotal: fa && fa[:default_subtotal] == false ? 0 : nil,
                    insertBlankRow: fa && fa[:insert_blank_row] ? 1 : nil,
                    insertPageBreak: fa && fa[:insert_page_break] ? 1 : nil,
                    includeNewItemsInFilter: fa && fa[:include_new_items_in_filter] ? 1 : nil
                  }
                  field_items = pivot_table[:items] && pivot_table[:items][fi]
                  axis_field = pivot_table[:row_fields].include?(fi) || pivot_table[:col_fields].include?(fi)
                  # The default subtotal item goes with the default subtotal; a field with
                  # defaultSubtotal="0" must not list it.
                  default_subtotal = !(fa && fa[:default_subtotal] == false)
                  if field_items || (axis_field && default_subtotal)
                    # A row or column field needs an <items> list; without known items it holds only the
                    # default subtotal, which Excel fills in when it refreshes the cache on open.
                    field_items ||= []
                    xml.tag("pivotField", pf_attrs) do
                      xml.tag("items", { count: field_items.size + (default_subtotal ? 1 : 0) }) do
                        field_items.size.times { |ix| xml.empty_tag("item", { x: ix }) }
                        xml.empty_tag("item", { t: "default" }) if default_subtotal
                      end
                    end
                  else
                    xml.empty_tag("pivotField", pf_attrs)
                  end
                end
              end

              unless pivot_table[:row_fields].empty?
                xml.tag("rowFields", { count: pivot_table[:row_fields].size }) do
                  pivot_table[:row_fields].each { |f| xml.empty_tag("field", { x: f || "" }) }
                end
              end

              unless pivot_table[:col_fields].empty?
                xml.tag("colFields", { count: pivot_table[:col_fields].size }) do
                  pivot_table[:col_fields].each { |f| xml.empty_tag("field", { x: f || "" }) }
                end
              end

              unless pivot_table[:data_fields].empty?
                xml.tag("dataFields", { count: pivot_table[:data_fields].size }) do
                  pivot_table[:data_fields].each do |df|
                    xml.empty_tag("dataField", {
                                    name: df[:name] || "",
                                    fld: (df[:field].nil? ? df[:fld] : df[:field]) || "",
                                    subtotal: Elements::Enums.to_xml(:data_consolidate_function, df[:subtotal] || :sum),
                                    showDataAs: Elements::Enums.to_xml(:show_data_as, df[:show_data_as]),
                                    baseField: df[:base_field],
                                    baseItem: df[:base_item],
                                    numFmtId: df[:number_format_id]
                                  })
                  end
                end
              end

              if (psi = pivot_table[:pivot_table_style])
                xml.empty_tag("pivotTableStyleInfo", {
                                name: psi[:name],
                                showRowHeaders: xml_bool_attr(psi[:show_row_headers]),
                                showColHeaders: xml_bool_attr(psi[:show_col_headers]),
                                showRowStripes: xml_bool_attr(psi[:show_row_stripes]),
                                showColStripes: xml_bool_attr(psi[:show_col_stripes]),
                                showLastColumn: xml_bool_attr(psi[:show_last_column])
                              })
              end
            end
          end
        end

        # : (untyped pivot_table, untyped _cache_id) -> untyped
        def generate_pivot_cache_definition_xml(pivot_table, _cache_id)
          pcd_attrs = {
            xmlns: SSML_NS,
            "xmlns:r": DOC_REL_NS,
            "r:id": "rId1",
            refreshOnLoad: 1,
            saveData: pivot_table[:cache_save_data] == false ? 0 : nil,
            enableRefresh: pivot_table[:cache_enable_refresh] == false ? 0 : nil,
            refreshedBy: pivot_table[:cache_refreshed_by],
            refreshedVersion: pivot_table[:cache_refreshed_version],
            createdVersion: pivot_table[:cache_created_version],
            recordCount: pivot_table[:cache_record_count],
            optimizeMemory: pivot_table[:cache_optimize_memory] ? 1 : nil
          }

          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("pivotCacheDefinition", pcd_attrs) do
              # The name of a table stands for its sheet and its range: Excel does not open a file with both.
              sheet_name, _, range = pivot_table[:source_ref].to_s.rpartition("!")
              ws_attrs = if pivot_table[:source_name]
                           { name: pivot_table[:source_name] }
                         else
                           { ref: (range unless range.empty?), sheet: (DslHelpers.unquoted_sheet_name(sheet_name) unless sheet_name.empty?) }.compact
                         end
              xml.tag("cacheSource", { type: "worksheet" }) do
                xml.empty_tag("worksheetSource", ws_attrs)
              end

              field_count = pivot_field_count(pivot_table)
              xml.tag("cacheFields", { count: field_count }) do
                field_count.times do |fi|
                  fname = if pivot_table[:field_names] && pivot_table[:field_names][fi]
                            pivot_table[:field_names][fi]
                          else
                            df = pivot_table[:data_fields].find { |d| (d[:field].nil? ? d[:fld] : d[:field]) == fi }
                            df ? df[:name] : "Field#{fi + 1}"
                          end
                  fa = pivot_table[:field_attrs] && pivot_table[:field_attrs][fi]
                  cf_attrs = {
                    name: fname || "",
                    numFmtId: (fa && fa[:cache_num_fmt_id]) || 0,
                    caption: fa && fa[:cache_caption] ? fa[:cache_caption] : nil,
                    formula: fa && fa[:cache_formula] ? fa[:cache_formula] : nil
                  }
                  field_items = pivot_table[:items] && pivot_table[:items][fi]
                  xml.tag("cacheField", cf_attrs) do
                    if field_items
                      write_shared_items_xml(xml, field_items)
                    else
                      xml.empty_tag("sharedItems")
                    end
                  end
                end
              end
            end
          end
        end

        # : (untyped pivot_table) -> ::Integer
        def pivot_field_count(pivot_table)
          used = [*pivot_table[:row_fields], *pivot_table[:col_fields], *pivot_table[:data_fields].map { |field| field[:field].nil? ? field[:fld] : field[:field] }]
          DslHelpers.pivot_field_count(pivot_table[:source_ref], pivot_table[:field_names], used)
        end

        # Writes <sharedItems> and its typed children for a cache field.
        # : (XmlBuilder xml, Array[untyped] values) -> void
        def write_shared_items_xml(xml, values)
          numbers = values.grep(Numeric)
          dates = values.grep(Date) + values.grep(Time)
          # A boolean counts as a text here, as in the files that Excel writes.
          texts = values.any? { |v| !v.nil? && !v.is_a?(Numeric) && !dates.include?(v) }
          stamps = dates.map { |date| date.strftime("%Y-%m-%dT%H:%M:%S") }
          attrs = {
            containsSemiMixedTypes: texts || values.include?(nil) ? nil : 0,
            containsNonDate: dates.empty? || dates.size < values.compact.size ? nil : 0,
            containsDate: dates.empty? ? nil : 1,
            containsString: texts ? nil : 0,
            containsBlank: values.include?(nil) ? 1 : nil,
            containsMixedTypes: [texts, !numbers.empty?, !dates.empty?].count(true) > 1 ? 1 : nil,
            containsNumber: numbers.empty? ? nil : 1,
            containsInteger: !numbers.empty? && numbers.all? { |n| n.is_a?(Integer) || n == n.to_i } ? 1 : nil,
            minValue: numbers.empty? ? nil : numbers.min,
            maxValue: numbers.empty? ? nil : numbers.max,
            minDate: stamps.min,
            maxDate: stamps.max,
            count: values.size
          }
          xml.tag("sharedItems", attrs) do
            values.each do |value|
              case value
              when nil then xml.empty_tag("m")
              when true, false then xml.empty_tag("b", { v: value ? 1 : 0 })
              when Numeric then xml.empty_tag("n", { v: value })
              when Date, Time then xml.empty_tag("d", { v: value.strftime("%Y-%m-%dT%H:%M:%S") })
              else xml.empty_tag("s", { v: value.to_s })
              end
            end
          end
        end

        # : (untyped pivot_table) -> untyped
        def generate_pivot_cache_records_xml(pivot_table)
          items = pivot_table[:items]
          XmlBuilder.build(declaration: :plain) do |xml|
            if items&.values&.any? { |v| v && !v.empty? }
              max_len = items.values.map { |v| v ? v.size : 0 }.max
              field_count = pivot_field_count(pivot_table)
              xml.tag("pivotCacheRecords", { xmlns: SSML_NS, count: max_len }) do
                max_len.times do |ri|
                  xml.tag("r") do
                    field_count.times do |fi|
                      field_items = items[fi]
                      if field_items
                        xml.empty_tag("x", { v: ri < field_items.size ? ri : 0 })
                      else
                        xml.empty_tag("n", { v: 0 })
                      end
                    end
                  end
                end
              end
            else
              xml.empty_tag("pivotCacheRecords", { xmlns: SSML_NS, count: 0 })
            end
          end
        end

        # : (untyped cache_id) -> untyped
        def generate_pivot_cache_rels(cache_id)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Relationships", { xmlns: REL_NS }) do
              xml.empty_tag("Relationship", {
                              Id: "rId1",
                              Type: "#{DOC_REL_NS}/pivotCacheRecords",
                              Target: "pivotCacheRecords#{cache_id}.xml"
                            })
            end
          end
        end

        # : (untyped cache_id) -> untyped
        def generate_pivot_table_rels(cache_id)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Relationships", { xmlns: REL_NS }) do
              xml.empty_tag("Relationship", {
                              Id: "rId1",
                              Type: "#{DOC_REL_NS}/pivotCacheDefinition",
                              Target: "../pivotCache/pivotCacheDefinition#{cache_id}.xml"
                            })
            end
          end
        end

        # : (untyped ext_link) -> untyped
        def generate_external_link_xml(ext_link)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("externalLink", { xmlns: SSML_NS, "xmlns:r": DOC_REL_NS }) do
              xml.tag("externalBook", { "r:id": "rId1" }) do
                unless ext_link[:sheet_names].empty?
                  xml.tag("sheetNames") do
                    ext_link[:sheet_names].each { |sn| xml.empty_tag("sheetName", { val: sn || "" }) }
                  end
                end
              end
            end
          end
        end

        # : (untyped ext_link) -> untyped
        def generate_external_link_rels(ext_link)
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Relationships", { xmlns: REL_NS }) do
              xml.empty_tag("Relationship", {
                              Id: "rId1",
                              Type: "#{DOC_REL_NS}/externalLinkPath",
                              Target: ext_link[:target] || "",
                              TargetMode: "External"
                            })
            end
          end
        end

        # : (untyped ct_xml) -> untyped
        def parse_extra_content_types(ct_xml)
          ct_xml.scan(/<Default\s+Extension="([^"]+)"\s+ContentType="([^"]+)"/).each do |ext, ct|
            @extra_ct_defaults[ext] ||= ct
          end
          ct_xml.scan(/<Override\s+PartName="([^"]+)"\s+ContentType="([^"]+)"/).each do |pn, ct|
            @extra_ct_overrides[pn] ||= ct
          end
        end

        # : (XmlBuilder xml, untyped element, untyped opts) -> void
        def write_line_end_xml(xml, element, opts)
          return unless opts

          xml.empty_tag("a:#{element}", {
                          type: line_token(:line_end_type, opts[:type], :type),
                          w: line_token(:line_end_size, opts[:w], :w),
                          len: line_token(:line_end_size, opts[:len], :len)
                        })
        end

        # The on/off properties of a rich text run (CT_RPrElt) and their elements. A key that is nil
        # writes nothing, and one that is false writes the element with val="0".
        RUN_FONT_FLAG_TAGS = { bold: "b", italic: "i", strike: "strike", outline: "outline", shadow: "shadow", condense: "condense", extend: "extend" }.freeze

        # : (XmlBuilder xml, untyped rich_text) -> void
        def write_rich_text_xml(xml, rich_text)
          rich_text.runs.each do |run|
            # Every attribute of the font, nil where the font does not set it.
            font = run.font&.deconstruct_keys(nil)
            xml.tag("r") do
              if font
                xml.tag("rPr") do
                  RUN_FONT_FLAG_TAGS.each do |key, tag|
                    flag = font[key]
                    xml.empty_tag(tag, flag ? XmlBuilder::EMPTY_HASH : { val: 0 }) unless flag.nil?
                  end
                  if (underline = font[:underline])
                    xml.empty_tag("u", underline == :single ? XmlBuilder::EMPTY_HASH : { val: Elements::Enums.to_xml(:underline, underline) })
                  end
                  if (vertical_align = font[:vertical_align])
                    xml.empty_tag("vertAlign", { val: Elements::Enums.to_xml(:vertical_align_run, vertical_align) })
                  end
                  xml.empty_tag("sz", { val: font[:size] }) if font[:size]
                  write_color_xml(xml, font[:color])
                  xml.empty_tag("rFont", { val: font[:name] }) if font[:name]
                  xml.empty_tag("family", { val: font[:family] }) if font[:family]
                  xml.empty_tag("charset", { val: font[:charset] }) if font[:charset]
                  xml.empty_tag("scheme", { val: Elements::Enums.to_xml(:font_scheme, font[:scheme]) }) if font[:scheme]
                end
              end
              xml.xstring_tag("t", run.text)
            end
          end
        end

        # : (XmlBuilder xml, untyped cell_ref, untyped value, untyped style_idx, ?untyped? sst, ?ph: untyped?, ?cm: ::Integer?, ?vm: ::Integer?) -> void
        def write_cell_xml(xml, cell_ref, value, style_idx, sst = nil, ph: nil, cm: nil, vm: nil) # rubocop:disable Naming/MethodParameterName
          ph_val = ph ? 1 : nil
          case value
          when Xlsxrb::Elements::CellError
            xml.tag("c", { r: cell_ref || "", t: "e", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
              xml.text_tag("v", value.code)
            end
          when Xlsxrb::Elements::Formula
            f_attrs = case value.type
                      when :shared
                        { t: "shared", si: value.shared_index || "", ref: value.ref }
                      when :array
                        value.ref ? { t: "array", ref: value.ref } : {}
                      when :data_table
                        {
                          t: "dataTable",
                          dt2D: value.data_table_2d? ? 1 : nil,
                          dtr: value.data_table_row? ? 1 : nil,
                          r1: value.data_table_ref1,
                          r2: value.data_table_ref2
                        }
                      else
                        {}
                      end
            f_attrs[:ca] = 1 if value.calculate_always?
            f_attrs[:aca] = 1 if value.always_calculate_array?
            f_attrs[:bx] = 1 if value.assign_to_name?
            t_val = nil
            cached_val_str = value.cached_value.to_s
            case value.cached_value
            when String
              t_val = "str"
            when true
              t_val = "b"
              cached_val_str = "1"
            when false
              t_val = "b"
              cached_val_str = "0"
            end
            xml.tag("c", { r: cell_ref || "", t: t_val, s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
              if value.expression && !value.expression.empty?
                xml.text_tag("f", FormulaNames.to_file(value.expression), f_attrs)
              else
                xml.empty_tag("f", f_attrs)
              end
              xml.tag("v") { xml.xstring_text(cached_val_str) } unless value.cached_value.nil?
            end
          when Xlsxrb::Elements::RichText
            if sst
              rt_sst, = sst
              xml.tag("c", { r: cell_ref || "", t: "s", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
                xml.text_tag("v", rt_sst[value])
              end
            else
              xml.tag("c", { r: cell_ref || "", t: "inlineStr", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
                xml.tag("is") { write_rich_text_xml(xml, value) }
              end
            end
          when true, false
            xml.tag("c", { r: cell_ref || "", t: "b", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
              xml.text_tag("v", value ? 1 : 0)
            end
          when Time
            date1904 = @workbook_properties&.[](:date1904) ? true : false
            serial = Xlsxrb::Ooxml::Utils.datetime_to_serial(value, date1904: date1904)
            s_val = style_idx || resolve_style_index(datetime_num_fmt_id)
            xml.tag("c", { r: cell_ref || "", s: s_val, ph: ph_val, cm: cm, vm: vm }) { xml.text_tag("v", serial) }
          when Date
            date1904 = @workbook_properties&.[](:date1904) ? true : false
            serial = Xlsxrb::Ooxml::Utils.date_to_serial(value, date1904: date1904)
            s_val = style_idx || resolve_style_index(date_num_fmt_id)
            xml.tag("c", { r: cell_ref || "", s: s_val, ph: ph_val, cm: cm, vm: vm }) { xml.text_tag("v", serial) }
          when Numeric
            xml.tag("c", { r: cell_ref || "", s: style_idx, ph: ph_val, cm: cm, vm: vm }) { xml.text_tag("v", value) }
          else
            if sst
              _, str_sst = sst
              xml.tag("c", { r: cell_ref || "", t: "s", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
                xml.text_tag("v", str_sst[value.to_s])
              end
            else
              xml.tag("c", { r: cell_ref || "", t: "inlineStr", s: style_idx, ph: ph_val, cm: cm, vm: vm }) do
                xml.tag("is") { xml.xstring_tag("t", value) }
              end
            end
          end
        end

        # Returns the numFmtId for dates, registering it on first use.
        # : () -> untyped
        def date_num_fmt_id
          @date_num_fmt_id ||= add_number_format(Xlsxrb::Ooxml::Utils::DEFAULT_DATE_FORMAT)
        end

        # Returns the numFmtId for datetime, registering it on first use.
        # : () -> untyped
        def datetime_num_fmt_id
          @datetime_num_fmt_id ||= add_number_format(Xlsxrb::Ooxml::Utils::DEFAULT_DATETIME_FORMAT)
        end

        # Maps a numFmtId to a cellXfs index. Index 0 is the default (no format).
        # : (untyped style_value) -> (nil | untyped)
        def resolve_style_index(style_value)
          return nil if style_value.nil?

          # New-style: { xf_index: N } from set_cell_style.
          return style_value[:xf_index] if style_value.is_a?(Hash) && style_value.key?(:xf_index)

          # Legacy: raw number_format_id from set_cell_format — find or create matching xf entry.
          number_format_id = style_value
          @xf_index_map ||= begin
            map = {}
            @number_formats.each_with_index do |nf, _i|
              entry = { number_format_id: nf[:number_format_id], font_id: 0, fill_id: 0, border_id: 0 }
              map[nf[:number_format_id]] = style_place(@xf_entries, entry)
            end
            map
          end
          @xf_index_map[number_format_id]
        end

        # : (XmlBuilder xml, untyped filter) -> void
        def write_filter_xml(xml, filter)
          case filter[:type]
          when :filters
            attrs = {
              blank: filter[:blank] ? 1 : nil,
              calendarType: filter[:calendar_type]
            }
            has_values = filter[:values]&.any?
            has_date_groups = filter[:date_group_items]&.any?
            if has_values || has_date_groups
              xml.tag("filters", attrs) do
                filter[:values]&.each { |v| xml.empty_tag("filter", { val: v || "" }) }
                filter[:date_group_items]&.each do |dg|
                  xml.empty_tag("dateGroupItem", {
                                  dateTimeGrouping: dg[:date_time_grouping] || "",
                                  year: dg[:year],
                                  month: dg[:month],
                                  day: dg[:day],
                                  hour: dg[:hour],
                                  minute: dg[:minute],
                                  second: dg[:second]
                                })
                end
              end
            else
              xml.empty_tag("filters", attrs)
            end
          when :custom
            if filter[:filters]
              xml.tag("customFilters", { and: filter[:and] ? 1 : nil }) do
                filter[:filters].each do |cf|
                  xml.empty_tag("customFilter", { operator: cf[:operator] || "", val: cf[:val] || "" })
                end
              end
            else
              xml.tag("customFilters") do
                xml.empty_tag("customFilter", { operator: filter[:operator] || "", val: filter[:val] || "" })
              end
            end
          when :dynamic
            xml.empty_tag("dynamicFilter", {
                            type: filter[:dynamic_type] || "",
                            val: filter[:val],
                            valIso: filter[:val_iso],
                            maxVal: filter[:max_val],
                            maxValIso: filter[:max_val_iso]
                          })
          when :top10
            # top defaults to true in the schema, so false is written.
            top = (filter[:top] ? 1 : 0) unless filter[:top].nil?
            xml.empty_tag("top10", {
                            top: top,
                            percent: filter[:percent] ? 1 : nil,
                            val: filter[:val] || "",
                            filterVal: filter[:filter_val]
                          })
          when :color_filter
            xml.empty_tag("colorFilter", {
                            dxfId: filter[:dxf_id] || "",
                            cellColor: filter[:cell_color] == false ? 0 : nil
                          })
          when :icon_filter
            xml.empty_tag("iconFilter", {
                            iconSet: Elements::Enums.to_xml(:cf_icon_set, filter[:icon_set]) || "",
                            iconId: filter[:icon_id]
                          })
          end
        end

        # : (XmlBuilder xml, untyped rule) -> void
        def write_cf_rule(xml, rule)
          type = Elements::Enums.from_xml(:cf_type, rule[:type])
          rule_type = Elements::Enums.to_xml(:cf_type, type)
          did = rule[:dxf_id] || rule[:format_id]
          tp_str = Elements::Enums.to_xml(:cf_time_period, rule[:time_period])
          rule_attrs = {
            type: rule_type,
            priority: rule[:priority],
            operator: Elements::Enums.to_xml(:cf_operator, rule[:operator]),
            dxfId: did,
            stopIfTrue: rule[:stop_if_true] ? 1 : nil,
            aboveAverage: rule[:above_average] == false ? 0 : nil,
            equalAverage: rule[:equal_average] ? 1 : nil,
            rank: rule[:rank],
            percent: rule[:percent] ? 1 : nil,
            bottom: rule[:bottom] ? 1 : nil,
            text: rule[:text],
            timePeriod: tp_str,
            stdDev: rule[:std_dev]
          }

          case type
          when :cell_is, :expression, :above_average, :top10, :duplicate_values, :unique_values,
               :contains_text, :not_contains_text, :begins_with, :ends_with,
               :contains_blanks, :not_contains_blanks, :contains_errors, :not_contains_errors, :time_period
            formulas = if rule[:formulas]
                         Array(rule[:formulas])
                       elsif rule[:formula].is_a?(Array)
                         rule[:formula]
                       else
                         [rule[:formula]].compact
                       end
            if formulas.empty?
              xml.empty_tag("cfRule", rule_attrs)
            else
              xml.tag("cfRule", rule_attrs) do
                formulas.each { |f| xml.text_tag("formula", FormulaNames.to_file(f.to_s)) }
              end
            end
          when :color_scale
            cs = rule[:color_scale]
            xml.tag("cfRule", rule_attrs) do
              xml.tag("colorScale") do
                cs[:cfvo]&.each do |cfvo|
                  xml.empty_tag("cfvo", {
                                  type: Elements::Enums.to_xml(:cfvo_type, cfvo[:type]) || "",
                                  val: cfvo[:val],
                                  gte: cfvo[:gte] == false ? 0 : nil
                                })
                end
                cs[:colors]&.each { |c| write_cf_color_xml(xml, c) }
              end
            end
          when :data_bar
            db = rule[:data_bar]
            xml.tag("cfRule", rule_attrs) do
              xml.tag("dataBar", {
                        minLength: db[:min_length],
                        maxLength: db[:max_length],
                        showValue: xml_bool_attr(db[:show_value])
                      }) do
                db[:cfvo]&.each do |cfvo|
                  xml.empty_tag("cfvo", {
                                  type: Elements::Enums.to_xml(:cfvo_type, cfvo[:type]) || "",
                                  val: cfvo[:val],
                                  gte: cfvo[:gte] == false ? 0 : nil
                                })
                end
                write_cf_color_xml(xml, db[:color]) if db[:color]
              end
            end
          when :icon_set
            is = rule[:icon_set]
            xml.tag("cfRule", rule_attrs) do
              xml.tag("iconSet", {
                        iconSet: Elements::Enums.to_xml(:cf_icon_set, is[:icon_set]),
                        reverse: xml_bool_attr(is[:reverse]),
                        percent: xml_bool_attr(is[:percent]),
                        showValue: xml_bool_attr(is[:show_value])
                      }) do
                is[:cfvo]&.each do |cfvo|
                  xml.empty_tag("cfvo", {
                                  type: Elements::Enums.to_xml(:cfvo_type, cfvo[:type]) || "",
                                  val: cfvo[:val],
                                  gte: cfvo[:gte] == false ? 0 : nil
                                })
                end
              end
            end
          else
            xml.empty_tag("cfRule", rule_attrs)
          end
        end

        # Emits a <color> element for CF rules, accepting Elements::Color, a plain RGB string, or a hash.
        # : (XmlBuilder xml, untyped color) -> void
        def write_cf_color_xml(xml, color)
          if color.is_a?(Elements::Color) || color.is_a?(Hash)
            write_color_xml(xml, color)
          else
            xml.empty_tag("color", { rgb: color || "" })
          end
        end

        # : (untyped sheet_cells) -> ("A1" | ::String)
        def compute_dimension(sheet_cells)
          return "A1" if sheet_cells.empty?

          min_col = Float::INFINITY
          max_col = 0
          min_row = Float::INFINITY
          max_row = 0
          sheet_cells.each_key do |addr|
            col_letter = extract_column_letter(addr)
            row_num = extract_row_number(addr)
            col_idx = column_letter_to_index(col_letter)
            min_col = col_idx if col_idx < min_col
            max_col = col_idx if col_idx > max_col
            min_row = row_num if row_num < min_row
            max_row = row_num if row_num > max_row
          end
          start_col = index_to_column_letter(min_col)
          end_col = index_to_column_letter(max_col)
          "#{start_col}#{min_row}:#{end_col}#{max_row}"
        end

        # : (untyped index) -> untyped
        def index_to_column_letter(index)
          result = +""
          while index.positive?
            index -= 1
            result.prepend(("A".ord + (index % 26)).chr)
            index /= 26
          end
          result
        end

        # : () -> untyped
        def generate_core_properties_xml
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("cp:coreProperties", {
                      "xmlns:cp": CP_NS,
                      "xmlns:dc": DC_NS,
                      "xmlns:dcterms": DCTERMS_NS,
                      "xmlns:xsi": XSI_NS
                    }) do
              xml.text_tag("dc:title", @core_properties[:title]) if @core_properties[:title]
              xml.text_tag("dc:subject", @core_properties[:subject]) if @core_properties[:subject]
              xml.text_tag("dc:creator", @core_properties[:creator]) if @core_properties[:creator]
              xml.text_tag("cp:keywords", @core_properties[:keywords]) if @core_properties[:keywords]
              xml.text_tag("dc:description", @core_properties[:description]) if @core_properties[:description]
              xml.text_tag("cp:lastModifiedBy", @core_properties[:last_modified_by]) if @core_properties[:last_modified_by]
              xml.text_tag("cp:revision", @core_properties[:revision]) if @core_properties[:revision]
              if @core_properties[:created]
                created_val = @core_properties[:created]
                created_str = if created_val.respond_to?(:iso8601)
                                created_val.respond_to?(:getutc) ? created_val.getutc.iso8601 : created_val.iso8601
                              else
                                created_val
                              end
                xml.text_tag("dcterms:created", created_str, { "xsi:type": "dcterms:W3CDTF" })
              end
              if @core_properties[:modified]
                modified_val = @core_properties[:modified]
                modified_str = if modified_val.respond_to?(:iso8601)
                                 modified_val.respond_to?(:getutc) ? modified_val.getutc.iso8601 : modified_val.iso8601
                               else
                                 modified_val
                               end
                xml.text_tag("dcterms:modified", modified_str, { "xsi:type": "dcterms:W3CDTF" })
              end
              xml.text_tag("cp:category", @core_properties[:category]) if @core_properties[:category]
              xml.text_tag("cp:contentStatus", @core_properties[:content_status]) if @core_properties[:content_status]
              xml.text_tag("dc:language", @core_properties[:language]) if @core_properties[:language]
            end
          end
        end

        # : () -> untyped
        def generate_app_properties_xml
          app_val = @app_properties[:app_name] || @app_properties[:application]
          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Properties", { xmlns: APP_NS, "xmlns:vt": VT_NS }) do
              xml.text_tag("Application", app_val) if app_val
              xml.text_tag("AppVersion", @app_properties[:app_version]) if @app_properties[:app_version]
              xml.text_tag("DocSecurity", @app_properties[:document_security].to_s) unless @app_properties[:document_security].nil?
              unless @app_properties[:scale_crop].nil?
                xml.text_tag("ScaleCrop", @app_properties[:scale_crop] ? "true" : "false")
              end
              if @app_properties[:heading_pairs] && !@app_properties[:heading_pairs].empty?
                hp = @app_properties[:heading_pairs]
                xml.tag("HeadingPairs") do
                  xml.tag("vt:vector", { size: hp.size * 2, baseType: "variant" }) do
                    hp.each do |label, count|
                      xml.tag("vt:variant") { xml.text_tag("vt:lpstr", label) }
                      xml.tag("vt:variant") { xml.text_tag("vt:i4", count) }
                    end
                  end
                end
              end
              if @app_properties[:titles_of_parts] && !@app_properties[:titles_of_parts].empty?
                tp = @app_properties[:titles_of_parts]
                xml.tag("TitlesOfParts") do
                  xml.tag("vt:vector", { size: tp.size, baseType: "lpstr" }) do
                    tp.each { |t| xml.text_tag("vt:lpstr", t) }
                  end
                end
              end
              xml.text_tag("Manager", @app_properties[:manager]) if @app_properties[:manager]
              xml.text_tag("Company", @app_properties[:company]) if @app_properties[:company]
              unless @app_properties[:links_up_to_date].nil?
                xml.text_tag("LinksUpToDate", @app_properties[:links_up_to_date] ? "true" : "false")
              end
              xml.text_tag("SharedDoc", @app_properties[:shared_document] ? "true" : "false") unless @app_properties[:shared_document].nil?
              xml.text_tag("HyperlinkBase", @app_properties[:hyperlink_base]) if @app_properties[:hyperlink_base]
              unless @app_properties[:hyperlinks_changed].nil?
                xml.text_tag("HyperlinksChanged", @app_properties[:hyperlinks_changed] ? "true" : "false")
              end
            end
          end
        end

        # : () -> untyped
        def generate_custom_properties_xml
          custom_ns = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
          list = if @custom_properties.is_a?(Hash)
                   @custom_properties.map do |name, val|
                     if val.is_a?(Elements::CustomProperty) || (val.respond_to?(:name) && val.respond_to?(:value))
                       {
                         name: val.name || name.to_s,
                         value: val.value,
                         type: val.type,
                         link_target: val.respond_to?(:link_target) ? val.link_target : nil
                       }
                     elsif val.is_a?(Hash)
                       { name: val[:name] || name.to_s, value: val[:value], type: val[:type], link_target: val[:link_target] }
                     else
                       { name: name.to_s, value: val, type: nil }
                     end
                   end
                 else
                   @custom_properties.map do |prop|
                     if prop.is_a?(Elements::CustomProperty) || (prop.respond_to?(:name) && prop.respond_to?(:value))
                       {
                         name: prop.name,
                         value: prop.value,
                         type: prop.type,
                         link_target: prop.respond_to?(:link_target) ? prop.link_target : nil
                       }
                     else
                       prop
                     end
                   end
                 end

          XmlBuilder.build(declaration: :plain) do |xml|
            xml.tag("Properties", { xmlns: custom_ns, "xmlns:vt": VT_NS }) do
              list.each_with_index do |prop, idx|
                fmtid = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
                xml.tag("property", { fmtid: fmtid, pid: idx + 2, name: prop[:name] || "", linkTarget: prop[:link_target] }) do
                  case prop[:type]
                  when :integer
                    xml.text_tag("vt:i4", prop[:value])
                  when :float
                    xml.text_tag("vt:r8", prop[:value])
                  when :boolean
                    xml.text_tag("vt:bool", prop[:value] ? "true" : "false")
                  when :date
                    val = prop[:value].respond_to?(:getutc) ? prop[:value].getutc.iso8601 : prop[:value]
                    xml.text_tag("vt:filetime", val)
                  else
                    xml.text_tag("vt:lpwstr", prop[:value])
                  end
                end
              end
            end
          end
        end

        # : (XmlBuilder xml, Hash[Symbol, untyped] pivot_sel) -> void
        def self.write_pivot_selection_xml(xml, pivot_sel)
          attrs = {
            pane: pivot_sel[:pane],
            showHeader: bool_attr_value(pivot_sel[:show_header]),
            label: bool_attr_value(pivot_sel[:label]),
            data: bool_attr_value(pivot_sel[:data]),
            extendable: bool_attr_value(pivot_sel[:extendable]),
            count: pivot_sel[:count],
            axis: pivot_sel[:axis],
            dimension: pivot_sel[:dimension],
            start: pivot_sel[:start],
            min: pivot_sel[:min],
            max: pivot_sel[:max],
            activeRow: pivot_sel[:active_row],
            activeCol: pivot_sel[:active_col],
            previousRow: pivot_sel[:previous_row],
            previousCol: pivot_sel[:previous_col],
            click: pivot_sel[:click],
            "r:id": pivot_sel[:r_id]
          }
          xml.tag("pivotSelection", attrs) do
            write_pivot_area_xml(xml, pivot_sel[:pivot_area] || {})
          end
        end

        # : (XmlBuilder xml, Hash[Symbol, untyped] pivot_area) -> void
        def self.write_pivot_area_xml(xml, pivot_area)
          attrs = {
            field: pivot_area[:field],
            type: pivot_area[:type],
            dataOnly: bool_attr_value(pivot_area[:data_only]),
            labelOnly: bool_attr_value(pivot_area[:label_only]),
            grandRow: bool_attr_value(pivot_area[:grand_row]),
            grandCol: bool_attr_value(pivot_area[:grand_col]),
            cacheIndex: bool_attr_value(pivot_area[:cache_index]),
            outline: bool_attr_value(pivot_area[:outline]),
            offset: pivot_area[:offset],
            collapsedLevelsAreSubtotals: bool_attr_value(pivot_area[:collapsed_levels_are_subtotals]),
            axis: pivot_area[:axis],
            fieldPosition: pivot_area[:field_position]
          }
          refs = pivot_area[:references] || []
          if refs.empty?
            xml.empty_tag("pivotArea", attrs)
          else
            xml.tag("pivotArea", attrs) do
              xml.tag("references", { count: refs.size }) do
                refs.each do |ref|
                  ref_attrs = {
                    field: ref[:field],
                    count: ref[:count] || ref[:values]&.size,
                    selected: bool_attr_value(ref[:selected]),
                    byPosition: bool_attr_value(ref[:by_position]),
                    relative: bool_attr_value(ref[:relative])
                  }
                  vals = ref[:values] || []
                  if vals.empty?
                    xml.empty_tag("reference", ref_attrs)
                  else
                    xml.tag("reference", ref_attrs) do
                      vals.each { |v| xml.empty_tag("x", { v: v }) }
                    end
                  end
                end
              end
            end
          end
        end

        # : (untyped val) -> (nil | ::Integer)
        def self.bool_attr_value(val)
          return nil if val.nil?

          val ? 1 : 0
        end

        private

        # : (untyped val) -> (nil | ::Integer)
        def xml_bool_attr(val)
          return nil if val.nil?

          val ? 1 : 0
        end
      end
    end
  end
end
