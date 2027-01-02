# frozen_string_literal: true

# rbs_inline: enabled

require "stringio"
require_relative "xml_builder"
require_relative "zip_writer"
require_relative "worksheet_writer"

module Xlsxrb
  module Ooxml
    # Orchestrates writing a complete XLSX workbook.
    # Generates all required OpenXML parts and assembles them into a ZIP.
    class WorkbookWriter
      SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
      REL_NS  = "http://schemas.openxmlformats.org/package/2006/relationships"
      CT_NS   = "http://schemas.openxmlformats.org/package/2006/content-types"
      DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

      # Wraps a ZipWriter entry to provide a standard IO-like #write interface.
      class ZipEntryIO
        def initialize(zip)
          @zip = zip
        end

        def write(data)
          @zip.write_data(data)
        end

        alias << write
      end

      def self.write(target, sheets:, shared_strings: [], shared_strings_index: nil, styles: nil,
                     defined_names: nil, core_properties: nil, app_properties: nil,
                     custom_properties: nil, workbook_protection: nil, workbook_properties: nil,
                     workbook_view: nil, calculation_properties: nil, external_links: nil, theme: nil, workbook_attributes: nil,
                     loaded: nil, compression_level: DEFAULT_COMPRESSION_LEVEL, compression_threads: DEFAULT_COMPRESSION_THREADS)
        writer = new(sheets: sheets, shared_strings: shared_strings, shared_strings_index: shared_strings_index, styles: styles,
                     defined_names: defined_names, core_properties: core_properties,
                     app_properties: app_properties, custom_properties: custom_properties,
                     workbook_protection: workbook_protection, workbook_properties: workbook_properties,
                     workbook_view: workbook_view, calculation_properties: calculation_properties, external_links: external_links, theme: theme, workbook_attributes: workbook_attributes,
                     loaded: loaded, compression_level: compression_level, compression_threads: compression_threads)
        writer.write_to(target)
      end

      # Returns the part name the background image of the sheet at +sheet_number+ (1-based) is written to.
      #
      # @api private
      #: (Integer sheet_number, String ext) -> String
      def self.background_media_path(sheet_number, ext)
        "xl/media/sheet#{sheet_number}_bg.#{ext}"
      end

      # Returns the part name the header or footer image with +number+ (1-based, counted across the
      # sheets of the workbook) is written to.
      #
      # @api private
      #: (Integer number, String ext) -> String
      def self.header_footer_media_path(number, ext)
        "xl/media/hf_image#{number}.#{ext}"
      end

      # Returns the stylesheet part (xl/styles.xml) that a workbook with +styles+ is written with.
      #
      # @api private
      #: (untyped styles) -> String
      def self.styles_xml(styles)
        new(sheets: [], styles: styles).send(:build_styles_xml)
      end

      def initialize(sheets:, shared_strings: [], shared_strings_index: nil, styles: nil,
                     defined_names: nil, core_properties: nil, app_properties: nil,
                     custom_properties: nil, workbook_protection: nil, workbook_properties: nil,
                     workbook_view: nil, calculation_properties: nil, external_links: nil, theme: nil, workbook_attributes: nil, dynamic_formulas: false,
                     loaded: nil, compression_level: DEFAULT_COMPRESSION_LEVEL, compression_threads: DEFAULT_COMPRESSION_THREADS)
        @sheets = sheets
        # What Xlsxrb.load kept of the workbook, or nil. What a file leaves out is not filled in, but for changed styles.
        @loaded = loaded
        @loaded_styles = loaded ? loaded.styles?(styles) : false
        @shared_strings = shared_strings || []
        @shared_strings_index = shared_strings_index
        @styles = styles || {}
        @added_dxfs = [] #: Array[Elements::DifferentialFormat]
        @defined_names = defined_names || []
        @core_properties = core_properties.is_a?(Elements::MetadataRecord) ? core_properties.to_h : (core_properties || {}).compact
        @app_properties = app_properties.is_a?(Elements::MetadataRecord) ? app_properties.to_h : (app_properties || {}).compact
        @custom_properties = custom_properties || []
        @workbook_protection = workbook_protection.is_a?(Elements::MetadataRecord) ? workbook_protection.to_h : workbook_protection
        @workbook_properties = workbook_properties.is_a?(Elements::MetadataRecord) ? workbook_properties.to_h : (workbook_properties || { update_links: :never })
        @workbook_view = workbook_view.is_a?(Elements::MetadataRecord) ? workbook_view.to_h : (workbook_view || {})
        @calculation_properties = calculation_properties.is_a?(Elements::MetadataRecord) ? calculation_properties.to_h : (calculation_properties || {})
        @external_links = external_links || [] # The links to other workbooks that Xlsxrb.load kept.
        @theme = theme # The theme that Xlsxrb.load kept.
        @dynamic_formulas = dynamic_formulas # Whether a sheet that is written already has a formula that spills.
        # The attributes of workbook.xml that Xlsxrb.load kept, by element.
        @workbook_attributes = Hash.new { {} }.merge!(workbook_attributes || {})
        @compression_level = compression_level || DEFAULT_COMPRESSION_LEVEL
        @compression_threads = compression_threads
        @drawing_count = 0
        # The content type of each part of a chart and of a pivot table, and the extensions of the pictures
        # that are written for the parts of a loaded file.
        @chart_overrides = {} #: Hash[String, String]
        @pivot_overrides = {} #: Hash[String, String]
        @kept_media_extensions = [] #: Array[String]
        @written_media = Set.new #: Set[String]
        @comment_count = 0
        @vml_hf_count = 0
        @table_count = 0
        @pivot_table_count = 0
        @threaded_comment_count = 0
        @persons = []
      end

      # Writes the package to +target+, a path or a writable IO, and returns its size in bytes.
      #: (untyped target) -> Integer
      def write_to(target)
        raise ArgumentError, "Workbook must contain at least one sheet (Excel limitation)" if @sheets.empty?

        preprocess_conditional_formats!

        active_tab_idx = resolve_active_tab_index
        effective_active_idx = active_tab_idx || 0
        selected = @sheets.map { |sheet| sheet[:sheet_view].to_h[:tab_selected] } if @loaded
        # The tabs of a file stay as they are, unless a caller made another sheet the active one.
        keep_tabs = selected && (selected.none? || selected[effective_active_idx])

        archive = ZipWriter.open(target, compression_level: @compression_level, compression_threads: @compression_threads) do |zip|
          @sheets.each_with_index do |sheet, idx|
            info = prepare_sheet_auxiliary(sheet, idx)
            sheet_tables = sheet[:tables] || []

            sv = sheet[:sheet_view]
            sv = sv.to_h if sv && !sv.is_a?(Hash)
            if keep_tabs
              sv = sv&.except(:tab_selected) if sheet[:state] && sheet[:state] != :visible
            elsif idx == effective_active_idx
              sv = (sv || {}).merge(tab_selected: true)
            elsif sv&.key?(:tab_selected)
              sv = sv.dup
              sv.delete(:tab_selected)
            end

            zip.start_entry("xl/worksheets/sheet#{idx + 1}.xml")
            write_worksheet_xml(
              ZipEntryIO.new(zip),
              sheet,
              drawing_rid: info[:drawing_rid],
              picture_rid: info[:picture_rid],
              sheet_protection: sheet[:sheet_protection],
              auto_filter: sheet[:auto_filter],
              filter_columns: sheet[:filter_columns],
              sort_state: sheet[:sort_state],
              merge_cells: sheet[:merge_cells],
              conditional_formats: sheet[:conditional_formats],
              data_validations: sheet[:data_validations],
              hyperlinks: info[:enriched_hyperlinks].empty? ? nil : info[:enriched_hyperlinks],
              print_options: sheet[:print_options],
              page_margins: sheet[:page_margins],
              page_setup: sheet[:page_setup],
              header_footer: sheet[:header_footer],
              row_breaks: sheet[:row_breaks],
              column_breaks: sheet[:column_breaks],
              freeze_pane: sheet[:freeze_pane],
              split_pane: sheet[:split_pane],
              selection: sheet[:selection],
              sheet_view: sv,
              sheet_properties: sheet[:sheet_properties],
              sheet_format: sheet[:sheet_format],
              protected_ranges: sheet[:protected_ranges],
              cell_watches: sheet[:cell_watches],
              ignored_errors: sheet[:ignored_errors],
              phonetic_pr: sheet[:phonetic_properties] || sheet[:phonetic_pr],
              sheet_calc_pr: sheet[:sheet_calc_pr],
              tables: sheet_tables,
              table_start_rid: info[:table_start_rid],
              legacy_drawing_rid: info[:vml_rid],
              legacy_drawing_hf_rid: info[:vml_hf_rid],
              sparkline_groups: sheet[:sparkline_groups],
              what_if: sheet[:what_if]
            )
            zip.finish_entry
          end

          write_package_parts(zip)
          zip
        end
        archive.bytes_written
      end

      def prepare_sheet_auxiliary(sheet, idx)
        add_thread_comments(sheet) if sheet[:threaded_comments]&.any?
        sheet_comments = sheet[:comments] || []
        sheet_threaded_comments = sheet[:threaded_comments] || []
        sheet_tables = sheet[:tables] || []
        sheet_hyperlinks = sheet[:hyperlinks] || []
        has_drawing = drawing?(sheet)
        has_comments = sheet_comments.any?
        has_threaded_comments = sheet_threaded_comments.any?

        sheet_rels = []
        drawing_rid = nil
        vml_rid = nil
        vml_hf_rid = nil
        table_start_rid = nil
        picture_rid = nil
        hyperlink_rels = []

        if has_drawing
          @drawing_count += 1
          drawing_rid_num = sheet_rels.size + 1
          sheet_rels << { id: "rId#{drawing_rid_num}", type: "#{DOC_REL}/drawing", target: "../drawings/drawing#{@drawing_count}.xml" }
          drawing_rid = "rId#{drawing_rid_num}"
        end

        if has_comments
          @comment_count += 1
          comment_rid_num = sheet_rels.size + 1
          sheet_rels << { id: "rId#{comment_rid_num}", type: "#{DOC_REL}/comments", target: "../comments#{@comment_count}.xml" }
          vml_rid_num = sheet_rels.size + 1
          sheet_rels << { id: "rId#{vml_rid_num}", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing", target: "../drawings/vmlDrawing#{@comment_count}.vml" }
          vml_rid = "rId#{vml_rid_num}"
        end

        if has_threaded_comments
          @threaded_comment_count += 1
          tc_rid_num = sheet_rels.size + 1
          sheet_rels << { id: "rId#{tc_rid_num}", type: "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", target: "../threadedComments/threadedComment#{@threaded_comment_count}.xml" }
        end

        sheet_hyperlinks.each do |link|
          next unless link[:url]

          h_rid_num = sheet_rels.size + 1
          sheet_rels << { id: "rId#{h_rid_num}", type: "#{DOC_REL}/hyperlink", target: link[:url], target_mode: "External" }
          hyperlink_rels << h_rid_num
        end

        h_rid_idx = 0
        enriched_hyperlinks = sheet_hyperlinks.map do |link|
          if link[:url]
            rid = hyperlink_rels[h_rid_idx]
            h_rid_idx += 1
            link.merge(_rid: rid)
          else
            link
          end
        end

        unless sheet_tables.empty?
          table_start_rid = sheet_rels.size + 1
          sheet_tables.each do
            @table_count += 1
            t_rid_num = sheet_rels.size + 1
            sheet_rels << { id: "rId#{t_rid_num}", type: "#{DOC_REL}/table", target: "../tables/table#{@table_count}.xml" }
          end
        end

        sheet_pivot_tables = sheet[:pivot_tables] || []
        unless sheet_pivot_tables.empty?
          sheet_pivot_tables.each do
            @pivot_table_count += 1
            pt_rid_num = sheet_rels.size + 1
            sheet_rels << { id: "rId#{pt_rid_num}", type: "#{DOC_REL}/pivotTable", target: "../pivotTables/pivotTable#{@pivot_table_count}.xml" }
          end
        end

        bg_img = sheet[:background_image] || sheet[:background_picture] || sheet[:picture]
        if bg_img
          bg_data = if bg_img.is_a?(Hash)
                      bg_img[:file_data] || bg_img[:data]
                    else
                      (bg_img.respond_to?(:data) ? bg_img.data : bg_img)
                    end
          # The data is the image itself and is never read as a path (ADR 0012).
          bg_ext = if bg_img.is_a?(Hash)
                     (bg_img[:ext] || bg_img[:extension] || (bg_img[:filename] && File.extname(bg_img[:filename]).delete_prefix(".")) || "png").to_s.downcase
                   elsif bg_img.respond_to?(:extension) && bg_img.extension
                     bg_img.extension.to_s.downcase
                   elsif bg_img.respond_to?(:filename) && !File.extname(bg_img.filename.to_s).empty?
                     File.extname(bg_img.filename).delete_prefix(".").downcase
                   else
                     "png"
                   end
          if bg_data && !bg_data.empty?
            bg_ext = media_extension(bg_ext)
            p_rid_num = sheet_rels.size + 1
            picture_rid = "rId#{p_rid_num}"
            bg_path = media_path(self.class.background_media_path(idx + 1, bg_ext), bg_ext, bg_data, bg_img.is_a?(Hash) ? bg_img[:filename] : (bg_img.filename if bg_img.respond_to?(:filename)))
            sheet_rels << { id: picture_rid, type: "#{DOC_REL}/image", target: "../media/#{File.basename(bg_path)}" }
            sheet[:_bg_media] = { path: bg_path, data: bg_data.b, ext: bg_ext }
          end
        end

        hf_items = (sheet[:header_footer_images] || []).filter_map do |img|
          img_data = img.respond_to?(:data) ? img.data : (img[:data] || img[:file_data])
          next if img_data.nil? || img_data.empty?

          raw_ext = if img.respond_to?(:extension) && img.extension
                      img.extension
                    elsif img.is_a?(Hash) && (img[:extension] || img[:ext])
                      img[:extension] || img[:ext]
                    else
                      name = img.respond_to?(:filename) ? img.filename : img[:filename]
                      named = File.extname(name.to_s).delete_prefix(".")
                      named.empty? ? "png" : named
                    end
          hf_ext = media_extension(raw_ext.to_s.downcase)
          position = (img.respond_to?(:position) ? img.position : img[:position]) || "LH"
          raw_title = if img.respond_to?(:title) && img.title
                        img.title
                      elsif img.is_a?(Hash) && img[:title]
                        img[:title]
                      end
          { position: Elements::Enums.to_xml(:header_footer_position, position), data: img_data.b, ext: hf_ext, filename: img.respond_to?(:filename) ? img.filename : img[:filename], title: raw_title&.to_s, size: header_image_size(img, img_data) }
        end

        unless hf_items.empty?
          @vml_hf_count += 1
          vml_hf_rid_num = sheet_rels.size + 1
          vml_hf_rid = "rId#{vml_hf_rid_num}"
          sheet_rels << { id: vml_hf_rid, type: "#{DOC_REL}/vmlDrawing", target: "../drawings/vmlDrawingHF#{@vml_hf_count}.vml" }
          sheet[:_hf_images] = { vml_index: @vml_hf_count, items: hf_items }
        end

        sheet[:_prepared_rels] = sheet_rels
        sheet[:_enriched_hyperlinks] = enriched_hyperlinks

        {
          drawing_rid: drawing_rid,
          vml_rid: vml_rid,
          vml_hf_rid: vml_hf_rid,
          table_start_rid: table_start_rid,
          picture_rid: picture_rid,
          enriched_hyperlinks: enriched_hyperlinks,
          sheet_rels: sheet_rels
        }
      end

      # Returns whether +sheet+ has a drawing: an object, or an anchor of a loaded file without one.
      #: (Hash[Symbol, untyped] sheet) -> bool
      def drawing?(sheet)
        %i[images charts shapes kept_drawing].any? { |key| sheet[key]&.any? }
      end

      def write_auxiliary_parts(zip)
        drawing_idx = 0
        # The name of each picture, which is in the file once however often it is shown.
        media_names = {} #: Hash[[String, String], String]
        hf_media_idx = 0
        comment_idx = 0
        tc_idx = 0
        tc_writer = nil
        table_idx = 0
        table_ids = DslHelpers.own_numbers(@sheets.flat_map { |sheet| sheet[:tables] || [] }.map { |tbl| tbl.to_h[:id] })

        @sheets.each_with_index do |sheet, idx|
          sheet_comments = sheet[:comments] || []
          sheet_tables = sheet[:tables] || []
          has_comments = sheet_comments.any?
          sheet_rels = sheet[:_prepared_rels] || []

          if drawing?(sheet)
            drawing_idx += 1
            write_drawing(zip, sheet, drawing_idx, media_names)
          end

          if has_comments
            comment_idx += 1
            comment_writer = Xlsxrb::Ooxml::Writer.new
            sheet_comments.each do |c|
              vml_anchor = if c.respond_to?(:vml_anchor)
                             c.vml_anchor
                           elsif c.is_a?(Hash) && !c[:from_column].nil?
                             place = %i[from_column from_column_offset from_row from_row_offset to_column to_column_offset to_row to_row_offset]
                             Elements::Comment.new(**place.to_h { |name| [name, c[name] || 0] }).vml_anchor
                           elsif c.is_a?(Hash)
                             c[:anchor]
                           end
              ch = c.is_a?(Elements::MetadataRecord) ? c.to_h : c
              comment_writer.add_comment(ch[:cell] || ch[:ref], ch[:text], author: ch[:author] || "Author", visible: ch[:visible] == true,
                                                                           anchor: vml_anchor)
            end
            zip.add_entry("xl/comments#{comment_idx}.xml", comment_writer.send(:generate_comments_xml, comment_writer.comments))
            zip.add_entry("xl/drawings/vmlDrawing#{comment_idx}.vml", comment_writer.send(:generate_vml_drawing_xml, comment_writer.comments))
          end

          sheet_threaded_comments = sheet[:threaded_comments] || []
          if sheet_threaded_comments.any?
            tc_idx += 1
            tc_writer ||= Xlsxrb::Ooxml::Writer.new
            sheet_key = "__tc_#{tc_idx}"
            tc_writer.add_sheet(sheet_key)
            sheet_threaded_comments.each do |c|
              c = c.to_h if c.is_a?(Elements::MetadataRecord)
              tc_writer.add_threaded_comment(
                c[:cell] || c[:ref],
                c[:text],
                author: c[:author] || "Author",
                timestamp: c[:timestamp] || c[:dt] || c[:created],
                id: c[:id],
                parent_id: c[:parent_id],
                done: c.key?(:done) ? c[:done] : c[:resolved],
                user_id: c[:author_id] || c[:user_id],
                provider_id: c[:provider_id],
                sheet: sheet_key
              )
            end
            zip.add_entry(
              "xl/threadedComments/threadedComment#{tc_idx}.xml",
              tc_writer.send(:generate_threaded_comments_xml, tc_writer.threaded_comments(sheet: sheet_key))
            )
          end

          sheet_tables.each do |tbl|
            table_idx += 1
            zip.add_entry("xl/tables/table#{table_idx}.xml", build_table_xml(tbl, table_idx, table_ids.fetch(table_idx - 1)))
          end

          write_pivot_tables(zip, sheet)

          write_media(zip, sheet[:_bg_media][:path], sheet[:_bg_media][:data]) if sheet[:_bg_media]

          if (hf_bundle = sheet[:_hf_images])
            vml_hf_idx = hf_bundle[:vml_index]
            vml_hf_rels = []
            vml_shapes = []
            hf_bundle[:items].each_with_index do |item, item_i|
              hf_media_idx += 1
              path = media_path(self.class.header_footer_media_path(hf_media_idx, item[:ext]), item[:ext], item[:data], item[:filename])
              media_name = File.basename(path)
              write_media(zip, path, item[:data])
              rel_id = "rId#{item_i + 1}"
              vml_hf_rels << { id: rel_id, type: "#{DOC_REL}/image", target: "../media/#{media_name}" }
              vml_shapes << {
                position: item[:position],
                rel_id: rel_id,
                title: item[:title] || "hf_image#{hf_media_idx}",
                size: item[:size]
              }
            end
            zip.add_entry("xl/drawings/vmlDrawingHF#{vml_hf_idx}.vml", build_vml_hf_drawing_xml(vml_shapes))
            zip.add_entry("xl/drawings/_rels/vmlDrawingHF#{vml_hf_idx}.vml.rels", build_sheet_rels_from_list(vml_hf_rels))
          end

          zip.add_entry("xl/worksheets/_rels/sheet#{idx + 1}.xml.rels", build_sheet_rels_from_list(sheet_rels)) unless sheet_rels.empty?
        end

        return unless tc_writer

        @persons = tc_writer.persons
        return unless @persons.any?

        zip.add_entry("xl/persons/person.xml", tc_writer.send(:generate_persons_xml, @persons))
      end

      # Writes the drawing of a sheet with its charts and pictures.
      #: (ZipWriter zip, Hash[Symbol, untyped] sheet, Integer drawing_idx, Hash[[String, String], String] media_names) -> void
      def write_drawing(zip, sheet, drawing_idx, media_names)
        drawing_rels_data = [] #: Array[Hash[Symbol, untyped]]
        chart_writer = chart_writer_for(sheet)
        relate = lambda do |relationship|
          drawing_rels_data << relationship
          drawing_rels_data.size
        end

        entries = sheet[:kept_drawing] || { images: :pic, charts: :chart, shapes: :sp }.flat_map do |key, kind|
          (sheet[key] || []).each_index.map { |index| { kind: kind, index: index } }
        end
        drawing_parts = entries.map do |entry|
          case entry[:kind]
          when :kept
            relationship_ids = entry[:anchor].links.to_h do |link|
              relationship = case link.kind
                             when :image then { type: :image, target: "../media/#{add_kept_media(zip, media_names, link)}" }
                             when :image_link then { type: :image, target: link.value, external: true }
                             when :hyperlink then { type: :hyperlink, target: link.value, external: true }
                             when :place then { type: :hyperlink, target: link.value }
                             else { type: :chart, target: write_chart_part(zip, sheet, entry[:objects].fetch(link.value), chart_writer, media_names) }
                             end
              [link.id, "rId#{relate.call(relationship)}"]
            end
            if (moved = entry[:moved])
              moved = moved[:kind] == :pic ? [:image, sheet[:images][moved[:index]]] : [:shape, sheet[:shapes][moved[:index]]]
            end
            { kind: :kept, anchor: entry[:anchor], relationship_ids: relationship_ids, place: entry[:place], moved: moved }
          when :pic
            img = sheet[:images][entry[:index]]
            part = { kind: :pic, img: img, id: entry[:id], place: entry[:place] }
            # A picture of a loaded workbook has no data when the file has a link to it only.
            part[:rid_index] = relate.call({ type: :image, target: "../media/#{add_media(zip, media_names, media_extension(img[:extension] || img[:ext]), img[:file_data], img[:filename])}" }) if img[:file_data]
            part[:link_index] = relate.call({ type: :image, target: img[:link], external: true }) if img[:link]
            part
          when :chart
            target = write_chart_part(zip, sheet, entry, chart_writer, media_names)
            { kind: :chart, chart: entry[:chart], rid_index: relate.call({ type: :chart, target: target }), id: entry[:id], place: entry[:place] }
          else
            shape = sheet[:shapes][entry[:index]]
            { kind: :sp, shape: shape, id: shape.respond_to?(:id) ? shape.id : shape[:id], place: entry[:place] }
          end
        end

        writer = Xlsxrb::Ooxml::Writer.new
        zip.add_entry("xl/drawings/drawing#{drawing_idx}.xml", writer.send(:generate_drawing_xml, number_drawing_parts(drawing_parts)))
        return if drawing_rels_data.empty?

        zip.add_entry("xl/drawings/_rels/drawing#{drawing_idx}.xml.rels", writer.send(:generate_drawing_rels, drawing_rels_data))
      end

      # Returns a function that gives the writer of the charts of a sheet, which has the cells that their
      # caches are filled from: the ones of the sheet, and the ones of the other sheets that a reference
      # of a chart names. The function is given a sheet that a part of a loaded file names beside them. The
      # cells are not read for a sheet whose charts are all written as they were read.
      #: (Hash[Symbol, untyped] sheet) -> ^(?Hash[Symbol, untyped]?) -> Xlsxrb::Ooxml::Writer
      def chart_writer_for(sheet)
        writer = Xlsxrb::Ooxml::Writer.new
        held = [] #: Array[Hash[Symbol, untyped]]
        filled = false
        lambda do |named = nil|
          next writer if filled && named.nil?

          wanted = named ? [named] : [sheet, *chart_source_sheets(sheet, sheet[:charts] || [])]
          filled = true unless named
          wanted.each do |source|
            next if held.any? { |other| other.equal?(source) }

            held << source
            add_chart_source_cells(writer, source)
          end
          writer
        end
      end

      # Returns the charts of the sheets as a workbook has them that is loaded from the written file, by the name of the
      # sheet: with the defaults that are written, and with the values of the cells that they name.
      #: (Array[Elements::Worksheet] sheets, untyped workbook_properties) -> Hash[String, Array[Elements::Chart]]
      def self.completed_charts(sheets, workbook_properties)
        return {} if sheets.all? { |sheet| sheet.charts.empty? }

        new(sheets: sheets.map { |sheet| { name: sheet.name, rows: sheet.rows, charts: sheet.charts } }, workbook_properties: workbook_properties).completed_charts
      end

      #: () -> Hash[String, Array[Elements::Chart]]
      def completed_charts
        @sheets.reject { |sheet| sheet[:charts].empty? }.to_h do |sheet|
          writer = chart_writer_for(sheet).call
          [sheet[:name], sheet[:charts].map { |chart| writer.completed_chart(chart) }]
        end
      end

      # Writes the part of a chart, as it was read if +entry+ has it, and returns the target of the relationship
      # to it. The chart, which the writer of its frame takes, is added to the entry.
      #: (ZipWriter zip, Hash[Symbol, untyped] sheet, Hash[Symbol, untyped] entry, ^(?Hash[Symbol, untyped]?) -> Xlsxrb::Ooxml::Writer chart_writer, Hash[[String, String], String] media_names) -> String
      def write_chart_part(zip, sheet, entry, chart_writer, media_names)
        entry[:chart] = sheet[:charts][entry[:index]]
        number = @chart_number = (@chart_number || 0) + 1
        name = "chart#{number}.xml"
        @chart_overrides["/xl/charts/#{name}"] = CHART_CONTENT_TYPE
        part = entry[:part]
        if part && pivot_source_written?(part.xml)
          write_kept_chart(zip, part, name, number, chart_writer, media_names)
        else
          zip.add_entry("xl/charts/#{name}", chart_writer.call.send(:generate_chart_xml, entry[:chart]))
        end
        "../charts/#{name}"
      end

      CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
      PIVOT_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivot"
      private_constant :CHART_CONTENT_TYPE, :PIVOT_CONTENT_TYPE

      #: (ZipWriter zip, KeptParts::ChartPart part, String name, Integer number, ^(?Hash[Symbol, untyped]?) -> Xlsxrb::Ooxml::Writer chart_writer, Hash[[String, String], String] media_names) -> void
      def write_kept_chart(zip, part, name, number, chart_writer, media_names)
        relationships = part.links.map do |link|
          case link.kind
          when :image then { id: link.id, type: "#{DOC_REL}/image", target: "../media/#{add_kept_media(zip, media_names, link)}" }
          when :image_link then { id: link.id, type: "#{DOC_REL}/image", target: link.value, target_mode: "External" }
          else
            style = link.kind == :style
            target = "#{style ? "style" : "colors"}#{number}.xml"
            zip.add_entry("xl/charts/#{target}", XmlBuilder::XML_HEADER + link.value)
            @chart_overrides["/xl/charts/#{target}"] = style ? "application/vnd.ms-office.chartstyle+xml" : "application/vnd.ms-office.chartcolorstyle+xml"
            { id: link.id, type: style ? KeptParts::CHART_STYLE : KeptParts::CHART_COLORS, target: target }
          end
        end
        changed = @changed_sheets ||= @sheets.select { |sheet| sheet[:cells_changed] }
        xml = changed.empty? ? part.xml : part.with_values { |reference| chart_values(reference, changed, chart_writer) }
        zip.add_entry("xl/charts/#{name}", XmlBuilder::XML_HEADER + KeptParts::ChartPart.with_series_cache(xml))
        zip.add_entry("xl/charts/_rels/#{name}.rels", build_sheet_rels_from_list(relationships)) unless relationships.empty?
      end

      # Writes a picture once however often it is shown, and returns its name. The picture of a loaded workbook has the
      # name +filename+ if it can have it.
      #: (ZipWriter zip, Hash[[String, String], String] media_names, String extension, String data, String? filename) -> String
      def add_media(zip, media_names, extension, data, filename)
        kept = kept_media_name(filename, data)
        name = kept || media_names[[extension, data]] || free_media_name("image#{media_names.size + 1}.#{extension}", extension, data)
        media_names[[extension, data]] ||= name
        write_media(zip, "xl/media/#{name}", data)
        name
      end

      #: (ZipWriter zip, String path, String data) -> void
      def write_media(zip, path, data)
        zip.add_binary_entry(path, data) if @written_media.add?(path)
      end

      # Returns the path of a background picture or of one in a header or a footer: +path+, or the one that the picture
      # was read from if it can have it.
      #: (String path, String extension, String data, String? filename) -> String
      def media_path(path, extension, data, filename)
        "xl/media/#{kept_media_name(filename, data) || free_media_name(File.basename(path), extension, data)}"
      end

      # What the name of a part can hold (ECMA-376 Part 2, 6.2.2.2): the characters of a path segment of a URI, with the
      # others as %XX but for a slash, a backslash, a control character, and those that need no %XX.
      MEDIA_NAME_RE = /\A(?:[A-Za-z0-9\-._~!$&'()*+,;=:@]|%(?:20|2[1-9A-Ca-c]|3[A-Fa-f]|40|5[BbDdEe]|60|7[B-Db-d]|[89A-Fa-f]\h)){1,255}\z/
      private_constant :MEDIA_NAME_RE

      # Returns the names that the pictures of a loaded workbook keep, in lower case as the names of parts are compared,
      # each with its picture. Of two pictures with one name, the first has it.
      #: () -> Hash[String, [String, String]]
      def media_names_in_use
        @media_names_in_use ||= (@loaded ? @sheets.flat_map { |sheet| named_media(sheet) } : []).each_with_object({}) do |(name, extension, data), names|
          next unless name && data && name.b.match?(MEDIA_NAME_RE) && [nil, File.extname(name).delete_prefix(".").downcase].include?(extension&.downcase)

          names[name.downcase] ||= [name, data.b]
        end
      end

      # Returns the name, the extension, and the bytes of each picture of a sheet.
      #: (Hash[Symbol, untyped] sheet) -> Array[[String?, String?, String?]]
      def named_media(sheet)
        drawn = (sheet[:images] || []).map { |image| image.values_at(:filename, :ext, :file_data) }
        placed = [sheet[:background_image], *sheet[:header_footer_images]].compact.map { |image| [image.filename, image.extension, image.data] }
        parts = (sheet[:kept_drawing] || []).flat_map { |entry| [entry[:anchor], entry[:part], *entry[:objects]&.map { |object| object[:part] }] }
        kept = parts.compact.flat_map(&:links).select { |link| link.kind == :image }.map { |link| link.value.values_at(2, 0, 1) }
        drawn + placed + kept
      end

      #: (String? filename, String data) -> String?
      def kept_media_name(filename, data)
        name, held = media_names_in_use[filename.to_s.b.downcase]
        name if held == data.b
      end

      # Returns +name+, or the next number that is free if a loaded workbook has another picture with this name.
      #: (String name, String extension, String data) -> String
      def free_media_name(name, extension, data)
        return name unless @loaded

        number = 0
        name = "image#{number += 1}.#{extension}" while media_names_in_use.key?(name.downcase)
        media_names_in_use[name.downcase] = [name, data.b]
        name
      end

      #: (ZipWriter zip, Hash[[String, String], String] media_names, KeptParts::Link link) -> String
      def add_kept_media(zip, media_names, link)
        extension, data, filename = link.value
        @kept_media_extensions |= [extension]
        add_media(zip, media_names, extension, data, filename)
      end

      # Writes the pivot tables of a sheet. Those that are written as they were read share a cache as they did.
      #: (ZipWriter zip, Hash[Symbol, untyped] sheet) -> void
      def write_pivot_tables(zip, sheet)
        sheet_pivot_tables = sheet[:pivot_tables] || []
        return if sheet_pivot_tables.empty?

        pivot_writer = Xlsxrb::Ooxml::Writer.new
        written = 0
        sheet_pivot_tables.each_with_index do |pt, index|
          @pivot_table_parts = (@pivot_table_parts || 0) + 1
          table_name = "pivotTable#{@pivot_table_parts}.xml"
          kept = sheet[:kept_pivot_tables]&.at(index)
          if kept
            cache_number = write_kept_pivot_cache(zip, kept.cache)
            xml = XmlBuilder::XML_HEADER + KeptParts.with_root_attributes(kept.xml, { "cacheId" => cache_number })
          else
            data = DslHelpers.held_pivot_table(pt, sheet[:name], written += 1)
            cache_number = pivot_cache_numbers[Object.new] = pivot_cache_numbers.size + 1
            add_pivot_part(zip, "pivotCache/pivotCacheDefinition#{cache_number}.xml", "CacheDefinition", pivot_writer.send(:generate_pivot_cache_definition_xml, data))
            add_pivot_part(zip, "pivotCache/pivotCacheRecords#{cache_number}.xml", "CacheRecords", pivot_writer.send(:generate_pivot_cache_records_xml, data))
            zip.add_entry("xl/pivotCache/_rels/pivotCacheDefinition#{cache_number}.xml.rels", pivot_writer.send(:generate_pivot_cache_rels, cache_number))
            xml = pivot_writer.send(:generate_pivot_table_xml, data, cache_number)
          end
          add_pivot_part(zip, "pivotTables/#{table_name}", "Table", xml)
          zip.add_entry("xl/pivotTables/_rels/#{table_name}.rels", pivot_writer.send(:generate_pivot_table_rels, cache_number))
        end
      end

      #: (ZipWriter zip, String path, String kind, String xml) -> void
      def add_pivot_part(zip, path, kind, xml)
        zip.add_entry("xl/#{path}", xml)
        @pivot_overrides["/xl/#{path}"] = "#{PIVOT_CONTENT_TYPE}#{kind}+xml"
      end

      # The number of each cache of a pivot table that is written.
      #: () -> Hash[untyped, Integer]
      def pivot_cache_numbers
        @pivot_cache_numbers ||= {}.compare_by_identity
      end

      # Writes the cache of a pivot table as it was read, once, and returns its number.
      #: (ZipWriter zip, KeptParts::PivotCachePart cache) -> Integer
      def write_kept_pivot_cache(zip, cache)
        pivot_cache_numbers.fetch(cache) do
          number = pivot_cache_numbers[cache] = pivot_cache_numbers.size + 1
          # Excel reads the values of the source again when the cells have changed since the cache was made.
          sources = cache.source_sheet ? @sheets.select { |sheet| sheet[:name] == cache.source_sheet } : @sheets
          xml = sources.any? { |sheet| sheet[:cells_changed] } ? KeptParts.with_root_attributes(cache.xml, { "refreshOnLoad" => 1 }) : cache.xml
          add_pivot_part(zip, "pivotCache/pivotCacheDefinition#{number}.xml", "CacheDefinition", XmlBuilder::XML_HEADER + xml)
          if cache.records
            add_pivot_part(zip, "pivotCache/pivotCacheRecords#{number}.xml", "CacheRecords", XmlBuilder::XML_HEADER + cache.records)
            zip.add_entry("xl/pivotCache/_rels/pivotCacheDefinition#{number}.xml.rels",
                          build_sheet_rels_from_list([{ id: cache.records_id, type: "#{DOC_REL}/pivotCacheRecords", target: "pivotCacheRecords#{number}.xml" }]))
          end
          number
        end
      end

      # Returns whether the pivot table that a chart shows, if it shows one, is in the workbook.
      #: (String xml) -> bool
      def pivot_source_written?(xml)
        name = KeptParts.pivot_source_name(xml) or return true
        @pivot_table_names ||= @sheets.each_with_object({}) do |sheet, names|
          (sheet[:pivot_tables] || []).each do |pivot_table|
            [sheet[:name], "'#{sheet[:name].gsub("'", "''")}'"].each { |sheet_name| names["#{sheet_name}!#{pivot_table.name}"] = true }
          end
        end
        @pivot_table_names.key?(name.split("]", 2).last)
      end

      # Returns how many cells a reference of a chart names, with the value of each, or nil for a reference
      # that is not to one of the sheets +changed+.
      #: (String reference, Array[Hash[Symbol, untyped]] changed, ^(?Hash[Symbol, untyped]?) -> Xlsxrb::Ooxml::Writer chart_writer) -> [Integer, Array[[Integer, untyped]]]?
      def chart_values(reference, changed, chart_writer)
        named = changed.find { |sheet| sheet_reference?(reference, sheet[:name]) } or return
        chart_writer.call(named).send(:resolve_sheet_ref, reference)
      end

      #: (String reference, String name) -> bool
      def sheet_reference?(reference, name)
        reference.start_with?("#{name}!", "'#{name.gsub("'", "''")}'!")
      end

      def write_package_metadata(zip)
        zip.add_entry("[Content_Types].xml", build_content_types)
        zip.add_entry("_rels/.rels", build_root_rels)
        zip.add_entry("xl/workbook.xml", build_workbook_xml)
        zip.add_entry("xl/_rels/workbook.xml.rels", build_workbook_rels)
        zip.add_entry("xl/styles.xml", build_styles_xml) unless unstyled?
        write_shared_strings_xml(zip) unless @shared_strings.empty?
        @external_links.each_with_index do |link, idx|
          zip.add_binary_entry("xl/externalLinks/externalLink#{idx + 1}.xml", link[:xml])
          zip.add_entry("xl/externalLinks/_rels/externalLink#{idx + 1}.xml.rels", build_external_link_rels(link[:relationships]))
        end

        write_theme(zip) if @theme
        zip.add_entry("xl/metadata.xml", build_metadata_xml) if @dynamic_formulas

        # Document properties
        zip.add_entry("docProps/core.xml", build_core_properties_xml) unless @core_properties.empty?
        zip.add_entry("docProps/app.xml", build_app_properties_xml) unless @app_properties.empty?
        zip.add_entry("docProps/custom.xml", build_custom_properties_xml) unless @custom_properties.empty?
      end

      # Returns the part that says what the cm attribute of a cell with a formula that spills means.
      #: () -> String
      def build_metadata_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.tag("metadata", { xmlns: SSML_NS, "xmlns:xda": "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" }) do
          b.tag("metadataTypes", { count: 1 }) do
            flags = %w[copy pasteAll pasteValues merge splitFirst rowColShift clearFormats clearComments assign coerce cellMeta]
            b.empty_tag("metadataType", { name: "XLDAPR", minSupportedVersion: 120_000, **flags.to_h { |flag| [flag.to_sym, 1] } })
          end
          b.tag("futureMetadata", { name: "XLDAPR", count: 1 }) do
            b.tag("bk") do
              b.tag("extLst") do
                b.tag("ext", { uri: "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}" }) { b.empty_tag("xda:dynamicArrayProperties", { fDynamic: 1, fCollapsed: 0 }) }
              end
            end
          end
          b.tag("cellMetadata", { count: 1 }) do
            b.tag("bk") { b.empty_tag("rc", { t: 1, v: 0 }) }
          end
        end
        io.string
      end

      #: (untyped zip) -> void
      def write_theme(zip)
        zip.add_binary_entry("xl/theme/theme1.xml", @theme[:xml])
        return if @theme[:images].empty?

        rels = @theme[:images].each_with_index.map do |image, idx|
          target = "media/image#{idx + 1}.#{media_extension(image[:extension])}"
          zip.add_binary_entry("xl/theme/#{target}", image[:data])
          { id: image[:id], type: "#{DOC_REL}/image", target: target }
        end
        zip.add_entry("xl/theme/_rels/theme1.xml.rels", build_sheet_rels_from_list(rels))
      end

      def write_package_parts(zip)
        preprocess_conditional_formats!
        write_auxiliary_parts(zip)
        write_package_metadata(zip)
      end

      private

      def build_sheet_rels_from_list(rels)
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Relationships", { xmlns: REL_NS })
        rels.each do |rel|
          attrs = { Id: rel[:id], Type: rel[:type], Target: rel[:target] }
          attrs[:TargetMode] = rel[:target_mode] if rel[:target_mode]
          b.empty_tag("Relationship", attrs)
        end
        b.close_tag("Relationships")
        io.string
      end

      # A link to another workbook, by the path or the URL of the workbook, is outside the package.
      #: (Array[Hash[Symbol, String]] relationships) -> String
      def build_external_link_rels(relationships)
        build_sheet_rels_from_list(relationships.map { |rel| { id: rel[:id], type: rel[:type], target: rel[:target], target_mode: "External" } })
      end

      def build_content_types
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Types", { xmlns: CT_NS })
        b.empty_tag("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" })
        b.empty_tag("Default", { Extension: "xml", ContentType: "application/xml" })
        b.empty_tag("Default", { Extension: "vml", ContentType: "application/vnd.openxmlformats-officedocument.vmlDrawing" })
        b.empty_tag("Override", { PartName: "/xl/workbook.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" })
        b.empty_tag("Override", { PartName: "/xl/styles.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" }) unless unstyled?
        b.empty_tag("Override", { PartName: "/xl/sharedStrings.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" }) unless @shared_strings.empty?

        # Document properties
        b.empty_tag("Override", { PartName: "/docProps/core.xml", ContentType: "application/vnd.openxmlformats-package.core-properties+xml" }) unless @core_properties.empty?
        b.empty_tag("Override", { PartName: "/docProps/app.xml", ContentType: "application/vnd.openxmlformats-officedocument.extended-properties+xml" }) unless @app_properties.empty?
        b.empty_tag("Override", { PartName: "/docProps/custom.xml", ContentType: "application/vnd.openxmlformats-officedocument.custom-properties+xml" }) unless @custom_properties.empty?

        drawing_count = 0
        comment_count = 0
        threaded_comment_count = 0
        table_count = 0
        image_exts = {}
        @sheets.each_with_index do |sheet, idx|
          b.empty_tag("Override", { PartName: "/xl/worksheets/sheet#{idx + 1}.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" })

          sheet_images = sheet[:images] || []
          sheet_comments = sheet[:comments] || []
          sheet_tables = sheet[:tables] || []

          if drawing?(sheet)
            drawing_count += 1
            b.empty_tag("Override", { PartName: "/xl/drawings/drawing#{drawing_count}.xml", ContentType: "application/vnd.openxmlformats-officedocument.drawing+xml" })
            sheet_images.each do |img|
              ext = img[:extension] || img[:ext] || "png"
              next if image_exts[ext]

              b.empty_tag("Default", { Extension: ext, ContentType: media_content_type(ext) })
              image_exts[ext] = true
            end
          end

          if sheet[:_bg_media]
            bg_ext = sheet[:_bg_media][:ext]
            unless image_exts[bg_ext]
              b.empty_tag("Default", { Extension: bg_ext, ContentType: media_content_type(bg_ext) })
              image_exts[bg_ext] = true
            end
          end

          (sheet[:_hf_images]&.[](:items) || []).each do |item|
            hf_ext = item[:ext]
            next if image_exts[hf_ext]

            b.empty_tag("Default", { Extension: hf_ext, ContentType: media_content_type(hf_ext) })
            image_exts[hf_ext] = true
          end

          if sheet_comments.any?
            comment_count += 1
            b.empty_tag("Override", { PartName: "/xl/comments#{comment_count}.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml" })
          end

          if (sheet[:threaded_comments] || []).any?
            threaded_comment_count += 1
            b.empty_tag("Override", { PartName: "/xl/threadedComments/threadedComment#{threaded_comment_count}.xml", ContentType: "application/vnd.ms-excel.threadedcomments+xml" })
          end

          sheet_tables.each do |_tbl|
            table_count += 1
            b.empty_tag("Override", { PartName: "/xl/tables/table#{table_count}.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml" })
          end
        end
        { **@chart_overrides, **@pivot_overrides }.each { |name, type| b.empty_tag("Override", { PartName: name, ContentType: type }) }
        (@kept_media_extensions - image_exts.keys).each do |ext|
          b.empty_tag("Default", { Extension: ext, ContentType: media_content_type(ext) })
          image_exts[ext] = true
        end

        if @theme
          b.empty_tag("Override", { PartName: "/xl/theme/theme1.xml", ContentType: "application/vnd.openxmlformats-officedocument.theme+xml" })
          (@theme[:images].map { |image| image[:extension] }.uniq - image_exts.keys).each do |ext|
            b.empty_tag("Default", { Extension: ext, ContentType: media_content_type(ext) })
          end
        end
        @external_links.each_index do |idx|
          b.empty_tag("Override", { PartName: "/xl/externalLinks/externalLink#{idx + 1}.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml" })
        end
        b.empty_tag("Override", { PartName: "/xl/metadata.xml", ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml" }) if @dynamic_formulas
        b.empty_tag("Override", { PartName: "/xl/persons/person.xml", ContentType: "application/vnd.ms-excel.person+xml" }) if @persons.any?

        b.close_tag("Types")
        io.string
      end

      def build_root_rels
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Relationships", { xmlns: REL_NS })
        b.empty_tag("Relationship", {
                      Id: "rId1",
                      Type: "#{DOC_REL}/officeDocument",
                      Target: "xl/workbook.xml"
                    })
        rid = 1
        unless @core_properties.empty?
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                        Target: "docProps/core.xml"
                      })
        end
        unless @app_properties.empty?
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                        Target: "docProps/app.xml"
                      })
        end
        unless @custom_properties.empty?
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
                        Target: "docProps/custom.xml"
                      })
        end
        b.close_tag("Relationships")
        io.string
      end

      def build_workbook_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("workbook", {
                     xmlns: SSML_NS,
                     "xmlns:r": DOC_REL
                   })

        b.empty_tag("fileSharing", @workbook_attributes["fileSharing"]) if @workbook_attributes.key?("fileSharing")

        # Workbook properties
        if (@workbook_properties && !@workbook_properties.empty?) || @workbook_attributes.key?("workbookPr")
          attrs = {}
          attrs[:date1904] = boolean_text(@workbook_properties[:date1904]) unless @workbook_properties[:date1904].nil?
          attrs[:defaultThemeVersion] = @workbook_properties[:default_theme_version].to_s if @workbook_properties[:default_theme_version]
          attrs[:codeName] = @workbook_properties[:code_name] if @workbook_properties[:code_name]
          attrs[:filterPrivacy] = boolean_text(@workbook_properties[:filter_privacy]) unless @workbook_properties[:filter_privacy].nil?
          attrs[:updateLinks] = Elements::Enums.to_xml(:update_links, @workbook_properties[:update_links]) if @workbook_properties[:update_links]
          attrs[:refreshAllConnections] = boolean_text(@workbook_properties[:refresh_all_connections]) unless @workbook_properties[:refresh_all_connections].nil?
          attrs.merge!(@workbook_attributes["workbookPr"])
          b.empty_tag("workbookPr", attrs) unless attrs.empty?
        end

        # Workbook protection
        if @workbook_protection
          wp_attrs = {}
          wp = @workbook_protection
          legacy_password = wp[:legacy_password_hash] || wp[:workbook_password] || wp[:password]
          wp_attrs[:workbookPassword] = legacy_password.to_s if legacy_password
          wp_attrs[:workbookPasswordCharacterSet] = wp[:workbook_password_character_set].to_s if wp[:workbook_password_character_set]
          wp_attrs[:lockStructure] = boolean_text(wp[:lock_structure]) unless wp[:lock_structure].nil?
          wp_attrs[:lockWindows] = boolean_text(wp[:lock_windows]) unless wp[:lock_windows].nil?
          wp_attrs[:lockRevision] = boolean_text(wp[:lock_revision]) unless wp[:lock_revision].nil?
          legacy_rev_password = wp[:legacy_revisions_password_hash] || wp[:revisions_password]
          wp_attrs[:revisionsPassword] = legacy_rev_password.to_s if legacy_rev_password
          wp_attrs[:revisionsPasswordCharacterSet] = wp[:revisions_password_character_set].to_s if wp[:revisions_password_character_set]
          if wp[:algorithm_name]
            wp_attrs[:workbookAlgorithmName] = wp[:algorithm_name].to_s
            wp_attrs[:workbookHashValue] = wp[:hash_value].to_s if wp[:hash_value]
            wp_attrs[:workbookSaltValue] = wp[:salt_value].to_s if wp[:salt_value]
            wp_attrs[:workbookSpinCount] = wp[:spin_count].to_s if wp[:spin_count]
          end
          if wp[:revisions_algorithm_name]
            wp_attrs[:revisionsAlgorithmName] = wp[:revisions_algorithm_name].to_s
            wp_attrs[:revisionsHashValue] = wp[:revisions_hash_value].to_s if wp[:revisions_hash_value]
            wp_attrs[:revisionsSaltValue] = wp[:revisions_salt_value].to_s if wp[:revisions_salt_value]
            wp_attrs[:revisionsSpinCount] = wp[:revisions_spin_count].to_s if wp[:revisions_spin_count]
          end
          b.empty_tag("workbookProtection", wp_attrs) unless wp_attrs.empty?
        end

        # Workbook view: activeTab, firstSheet, showSheetTabs, tabRatio
        active_tab_idx = resolve_active_tab_index
        first_sheet_idx = resolve_first_sheet_index
        show_sheet_tabs = @workbook_view[:show_sheet_tabs]
        tab_ratio = @workbook_view[:tab_ratio]

        emit_active_tab = !@workbook_view[:active_sheet_index].nil? || active_tab_idx&.positive?

        has_book_views = emit_active_tab || first_sheet_idx || !show_sheet_tabs.nil? || tab_ratio || @workbook_attributes.key?("workbookView")
        if has_book_views
          bv_attrs = {}
          bv_attrs[:activeTab] = active_tab_idx.to_s if emit_active_tab
          bv_attrs[:firstSheet] = first_sheet_idx.to_s if first_sheet_idx
          bv_attrs[:showSheetTabs] = show_sheet_tabs ? "1" : "0" unless show_sheet_tabs.nil?
          bv_attrs[:tabRatio] = tab_ratio.to_s if tab_ratio
          bv_attrs.merge!(@workbook_attributes["workbookView"])
          b.open_tag("bookViews")
          b.empty_tag("workbookView", bv_attrs)
          b.close_tag("bookViews")
        end

        b.open_tag("sheets")
        @sheets.each_with_index do |sheet, idx|
          s_name = sheet.respond_to?(:name) ? sheet.name : sheet[:name]
          sheet_attrs = {
            name: s_name,
            sheetId: (idx + 1).to_s,
            "r:id": "rId#{idx + 1}"
          }
          state = sheet.respond_to?(:state) ? sheet.state : sheet[:state]
          sheet_attrs[:state] = Elements::Enums.to_xml(:sheet_state, state) if state && state != :visible && state.to_s != "visible"
          b.empty_tag("sheet", sheet_attrs)
        end
        b.close_tag("sheets")

        unless @external_links.empty?
          # The rIds of the links are the last ones in build_workbook_rels.
          b.open_tag("externalReferences")
          first_rid = @sheets.size + 2 + (@shared_strings.empty? ? 0 : 1) + pivot_cache_numbers.size + (@persons.empty? ? 0 : 1)
          @external_links.each_index { |idx| b.empty_tag("externalReference", { "r:id": "rId#{first_rid + idx}" }) }
          b.close_tag("externalReferences")
        end

        # Defined names
        unless @defined_names.empty?
          b.open_tag("definedNames")
          @defined_names.each do |dn|
            dn = dn.to_h if dn.is_a?(Elements::MetadataRecord)
            dn_attrs = { name: dn[:name] }
            dn_attrs[:comment] = dn[:comment].to_s if dn[:comment]
            local_id = dn[:local_sheet_id]
            target_name = (dn[:sheet] || dn[:local_sheet_name])&.to_s
            if !local_id && target_name
              matched_idx = sheet_place(target_name)
              local_id = matched_idx if matched_idx
            end
            dn_attrs[:localSheetId] = local_id.to_s if local_id
            dn_attrs[:hidden] = "1" if dn[:hidden]
            val = dn[:value] || (target_name && dn[:range] ? "'#{target_name}'!#{dn[:range]}" : dn[:range])
            b.tag("definedName", dn_attrs) { |_| b.text(FormulaNames.to_file(val.to_s)) }
          end
          b.close_tag("definedNames")
        end

        # Calculation properties: ask Excel to recalculate every formula when the file is opened
        calc_attrs = {}
        calc_attrs[:fullCalcOnLoad] = boolean_text(@calculation_properties[:full_calculation_on_load]) unless @calculation_properties[:full_calculation_on_load].nil?
        calc_attrs.merge!(@workbook_attributes["calcPr"])
        b.empty_tag("calcPr", calc_attrs) unless calc_attrs.empty?

        # Pivot caches
        if pivot_cache_numbers.size.positive?
          # rId for pivot caches starts after sheets + styles + sharedStrings
          # In build_workbook_rels: sheets(1..N), styles(N+1), sharedStrings(N+2 if present)
          pivot_rid_base = @sheets.size + 1 + (@shared_strings.empty? ? 0 : 1)
          b.open_tag("pivotCaches")
          pivot_cache_numbers.size.times do |i|
            b.empty_tag("pivotCache", { cacheId: (i + 1).to_s, "r:id": "rId#{pivot_rid_base + i + 1}" })
          end
          b.close_tag("pivotCaches")
        end

        b.empty_tag("fileRecoveryPr", @workbook_attributes["fileRecoveryPr"]) if @workbook_attributes.key?("fileRecoveryPr")
        b.close_tag("workbook")
        io.string
      end

      def build_workbook_rels
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Relationships", { xmlns: REL_NS })
        @sheets.each_with_index do |_sheet, idx|
          b.empty_tag("Relationship", {
                        Id: "rId#{idx + 1}",
                        Type: "#{DOC_REL}/worksheet",
                        Target: "worksheets/sheet#{idx + 1}.xml"
                      })
        end
        # The number stays free without a stylesheet: the references to other workbooks count on it.
        rid = @sheets.size + 1
        b.empty_tag("Relationship", { Id: "rId#{rid}", Type: "#{DOC_REL}/styles", Target: "styles.xml" }) unless unstyled?
        unless @shared_strings.empty?
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "#{DOC_REL}/sharedStrings",
                        Target: "sharedStrings.xml"
                      })
        end

        # Pivot cache relationships
        pivot_cache_numbers.size.times do |i|
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "#{DOC_REL}/pivotCacheDefinition",
                        Target: "pivotCache/pivotCacheDefinition#{i + 1}.xml"
                      })
        end

        if @persons.any?
          rid += 1
          b.empty_tag("Relationship", {
                        Id: "rId#{rid}",
                        Type: "http://schemas.microsoft.com/office/2017/10/relationships/person",
                        Target: "persons/person.xml"
                      })
        end

        @external_links.each_index do |idx|
          rid += 1
          b.empty_tag("Relationship", { Id: "rId#{rid}", Type: "#{DOC_REL}/externalLink", Target: "externalLinks/externalLink#{idx + 1}.xml" })
        end
        b.empty_tag("Relationship", { Id: "rId#{rid + 1}", Type: "#{DOC_REL}/theme", Target: "theme/theme1.xml" }) if @theme
        b.empty_tag("Relationship", { Id: "rId#{rid + 2}", Type: "#{DOC_REL}/sheetMetadata", Target: "metadata.xml" }) if @dynamic_formulas

        b.close_tag("Relationships")
        io.string
      end

      # Whether the workbook comes from a file without a stylesheet, and has got no style since.
      #: () -> bool
      def unstyled?
        @loaded_styles && @added_dxfs.empty? && @styles == Elements::Styles.new
      end

      def build_styles_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("styleSheet", { xmlns: SSML_NS })

        # Number formats
        raw_num_fmts = if @styles.respond_to?(:number_formats)
                         @styles.number_formats
                       else
                         @styles&.dig(:number_formats) || []
                       end
        number_formats = if raw_num_fmts.is_a?(Hash)
                           raw_num_fmts.map { |k, v| { number_format_id: k.to_i, format_code: v.to_s } }
                         elsif raw_num_fmts.is_a?(Array)
                           raw_num_fmts.map do |nf|
                             if nf.is_a?(Hash)
                               id = (nf[:number_format_id] || nf[:id]).to_i
                               code = (nf[:format_code] || nf[:code] || nf[:format]).to_s
                               { number_format_id: id, format_code: code }
                             elsif nf.is_a?(Array) && nf.size == 2
                               { number_format_id: nf[0].to_i, format_code: nf[1].to_s }
                             end
                           end.compact
                         else
                           []
                         end
        unless number_formats.empty?
          b.tag("numFmts", { count: number_formats.size.to_s }) do |_|
            number_formats.each do |nf|
              b.empty_tag("numFmt", { numFmtId: nf[:number_format_id].to_s, formatCode: nf[:format_code] })
            end
          end
        end

        # Fonts
        fonts = if @styles.respond_to?(:fonts)
                  @styles.fonts
                else
                  @styles&.dig(:fonts) || []
                end
        fonts = [{}] if fonts.empty? # At least one default font
        # A font that names no typeface or no size is written with that of the default font, which is
        # the first one. Excel takes a size that is left out from the default font by itself, and
        # LibreOffice takes 11 points.
        default_typeface = fonts.first.to_h.slice(:name, :family, :charset, :scheme).compact
        default_typeface[:name] ||= "Calibri"
        default_size = fonts.first.to_h[:size] || (11 if fonts == [{}])
        b.tag("fonts", { count: fonts.size.to_s }) do |_|
          fonts.each do |font_props|
            font_props = font_props.to_h if font_props.is_a?(Elements::MetadataRecord)
            font_props = default_typeface.merge(font_props) unless font_props[:name]
            b.tag("font") do |_|
              { bold: "b", italic: "i", strike: "strike", outline: "outline", shadow: "shadow", condense: "condense", extend: "extend" }.each do |key, name|
                b.empty_tag(name, font_props[key] ? {} : { val: "0" }) unless font_props[key].nil?
              end
              if font_props[:underline]
                u_val = font_props[:underline]
                if [true, :single, "single"].include?(u_val)
                  b.empty_tag("u")
                else
                  mapped_u = Elements::Enums.to_xml(:underline, u_val)
                  b.empty_tag("u", { val: mapped_u })
                end
              end
              va_val = font_props[:vertical_align]
              va_val ||= :superscript if font_props[:superscript]
              va_val ||= :subscript if font_props[:subscript]
              if va_val
                mapped_va = Elements::Enums.to_xml(:vertical_align_run, va_val)
                b.empty_tag("vertAlign", { val: mapped_va })
              end
              size = font_props[:size] || default_size
              b.empty_tag("sz", { val: font_size_text(size) }) if size
              color_attrs = color_tag_attrs(font_props[:color] || (font_props.key?(:rgb) || font_props.key?(:theme) || font_props.key?(:indexed) ? font_props : nil))
              b.empty_tag("color", color_attrs) if color_attrs
              b.empty_tag("name", { val: font_props[:name] })
              b.empty_tag("family", { val: font_props[:family].to_s }) if font_props[:family]
              b.empty_tag("charset", { val: font_props[:charset].to_s }) if font_props[:charset]
              b.empty_tag("scheme", { val: Elements::Enums.to_xml(:font_scheme, font_props[:scheme]) }) if font_props[:scheme]
            end
          end
        end

        # Fills
        fills = if @styles.respond_to?(:fills)
                  @styles.fills
                else
                  @styles&.dig(:fills) || []
                end
        fills = [{ pattern_type: "none" }, { pattern_type: "gray125" }] if fills.empty?
        b.tag("fills", { count: fills.size.to_s }) do |_|
          fills.each do |fill_props|
            fill_props = fill_props.to_h if fill_props.is_a?(Elements::MetadataRecord)
            b.tag("fill") do |_|
              if fill_props[:gradient]
                write_gradient_fill(b, fill_props[:gradient])
              else
                # A color alone is a solid fill, as a style takes it.
                pattern = fill_props[:pattern_type] || (fill_props.keys.any? { |key| key.to_s.include?("color") } ? "solid" : "none")
                b.tag("patternFill", { patternType: Elements::Enums.to_xml(:pattern_type, pattern) }) do |_|
                  fg_attrs = color_tag_attrs(fill_props[:foreground_color] || (fill_props[:foreground_color_theme] ? { theme: fill_props[:foreground_color_theme], tint: fill_props[:foreground_color_tint] } : nil) || (fill_props[:foreground_color_indexed] ? { indexed: fill_props[:foreground_color_indexed] } : nil))
                  b.empty_tag("fgColor", fg_attrs) if fg_attrs

                  bg_attrs = color_tag_attrs(fill_props[:background_color] || (fill_props[:background_color_theme] ? { theme: fill_props[:background_color_theme], tint: fill_props[:background_color_tint] } : nil) || (fill_props[:background_color_indexed] ? { indexed: fill_props[:background_color_indexed] } : nil))
                  b.empty_tag("bgColor", bg_attrs) if bg_attrs
                end
              end
            end
          end
        end

        # Borders
        borders = if @styles.respond_to?(:borders)
                    @styles.borders
                  else
                    @styles&.dig(:borders) || []
                  end
        borders = [{}] if borders.empty?
        b.tag("borders", { count: borders.size.to_s }) do |_|
          borders.each do |border_props|
            border_props = border_props.to_h if border_props.is_a?(Elements::MetadataRecord)
            border_attrs = {}
            border_attrs[:diagonalUp] = "1" if border_props[:diagonal_up]
            border_attrs[:diagonalDown] = "1" if border_props[:diagonal_down]
            border_attrs[:outline] = "0" if border_props[:outline] == false
            b.tag("border", border_attrs) do |_|
              %i[start end].each do |side|
                side_data = border_props[side]
                next unless side_data

                c_attrs = color_tag_attrs(side_data[:color])
                side_style = Elements::Enums.to_xml(:border_style, side_data[:style])
                if c_attrs
                  b.tag(side.to_s, { style: side_style }) { |_| b.empty_tag("color", c_attrs) }
                else
                  b.empty_tag(side.to_s, { style: side_style })
                end
              end
              %i[left right top bottom diagonal].each do |side|
                side_data = border_props[side]
                if side_data
                  b.tag(side.to_s, { style: Elements::Enums.to_xml(:border_style, side_data[:style]) }) do |_|
                    c_attrs = color_tag_attrs(side_data[:color])
                    b.empty_tag("color", c_attrs) if c_attrs
                  end
                else
                  b.empty_tag(side.to_s)
                end
              end
              %i[vertical horizontal].each do |side|
                side_data = border_props[side]
                next unless side_data

                c_attrs = color_tag_attrs(side_data[:color])
                side_style = Elements::Enums.to_xml(:border_style, side_data[:style])
                if c_attrs
                  b.tag(side.to_s, { style: side_style }) { |_| b.empty_tag("color", c_attrs) }
                else
                  b.empty_tag(side.to_s, { style: side_style })
                end
              end
            end
          end
        end

        # cellStyleXfs: the base formats that cellXfs and named cell styles refer to by xfId.
        style_xfs = if @styles.respond_to?(:cell_style_formats)
                      @styles.cell_style_formats
                    else
                      @styles&.dig(:cell_style_formats) || []
                    end
        style_xf_count = [style_xfs.size, 1].max
        unless @loaded_styles && style_xfs.empty?
          b.tag("cellStyleXfs", { count: style_xf_count.to_s }) do |_|
            style_xfs.each { |xf| write_xf(b, xf, style_xf_count: nil) }
            b.empty_tag("xf", { numFmtId: "0", fontId: "0", fillId: "0", borderId: "0" }) if style_xfs.empty?
          end
        end

        # Cell XFs (formatting)
        xf_entries = if @styles.respond_to?(:cell_formats)
                       @styles.cell_formats
                     else
                       @styles&.dig(:cell_formats) || @styles&.dig(:xf_entries) || []
                     end
        xf_count = [xf_entries.size, 1].max
        b.tag("cellXfs", { count: xf_count.to_s }) do |_|
          xf_entries.each { |xf| write_xf(b, xf, style_xf_count: style_xf_count) }
          # Add default if empty
          b.empty_tag("xf", { numFmtId: "0", fontId: "0", fillId: "0", borderId: "0" }) if xf_entries.empty?
        end

        # Named cell styles, such as Normal and Heading 1, kept from a loaded workbook.
        cell_styles = if @styles.respond_to?(:cell_styles)
                        @styles.cell_styles
                      else
                        @styles&.dig(:cell_styles) || []
                      end
        cell_styles = cell_styles.map { |cs| cs.is_a?(Elements::MetadataRecord) ? cs.to_h : cs }
                                 .select { |cs| cs[:name] && cs[:cell_style_format_id].to_i < style_xf_count }
        unless cell_styles.empty?
          b.tag("cellStyles", { count: cell_styles.size.to_s }) do |_|
            cell_styles.each do |cs|
              b.empty_tag(
                "cellStyle",
                {
                  name: cs[:name],
                  xfId: cs[:cell_style_format_id].to_i.to_s,
                  builtinId: cs[:builtin_id]&.to_s,
                  iLevel: cs[:outline_level]&.to_s,
                  hidden: (cs[:hidden] ? "1" : nil),
                  customBuiltin: (cs[:custom_builtin] ? "1" : nil)
                }.compact
              )
            end
          end
        end

        # Differential formats (for conditional formatting)
        differential_formats = if @styles.respond_to?(:differential_formats)
                                 @styles.differential_formats + @added_dxfs
                               else
                                 @styles&.dig(:differential_formats) || []
                               end
        unless differential_formats.empty?
          b.tag("dxfs", { count: differential_formats.size.to_s }) do |_|
            differential_formats.each do |dxf|
              d = dxf.is_a?(Elements::MetadataRecord) ? dxf.to_h : dxf
              b.tag("dxf") do |_|
                write_dxf_font(b, d[:font]) if d[:font]
                nf = d[:number_format]
                if nf
                  nf_h = nf.is_a?(Elements::MetadataRecord) ? nf.to_h : nf
                  b.empty_tag("numFmt", { numFmtId: nf_h[:number_format_id].to_s, formatCode: nf_h[:format_code].to_s })
                end
                write_dxf_fill(b, d[:fill]) if d[:fill]
                write_dxf_alignment(b, d[:alignment]) if d[:alignment]
                write_dxf_border(b, d[:border]) if d[:border]
                write_dxf_protection(b, d[:protection]) if d[:protection]
              end
            end
          end
        end

        write_table_styles(b, @styles.respond_to?(:table_styles) ? @styles.to_h[:table_styles] : nil)
        write_palette(b, *(@styles.respond_to?(:colors) ? [@styles.indexed_colors, @styles.recent_colors] : [[], []]))
        b.close_tag("styleSheet")
        io.string
      end

      # Writes the default styles of tables, and the styles that a loaded workbook defines. The element of a file can
      # say nothing, and is written as such.
      #: (XmlBuilder builder, Hash[Symbol, untyped]? table_styles) -> void
      def write_table_styles(builder, table_styles)
        return unless table_styles

        styles = table_styles[:styles] || []
        names = { defaultTableStyle: table_styles[:default_table_style], defaultPivotStyle: table_styles[:default_pivot_style] }.compact

        builder.tag("tableStyles", { count: styles.size.to_s, **names }) do |_|
          styles.each do |style|
            flags = style.slice(:pivot, :table).compact.transform_values { |flag| flag ? "1" : "0" }
            parts = style[:elements] || []
            builder.tag("tableStyle", { name: style[:name], **flags, count: parts.size.to_s }) do |_|
              parts.each { |part| builder.empty_tag("tableStyleElement", { type: Elements::Enums.to_xml(:table_style_type, part[:type]), size: part[:size]&.to_s, dxfId: part[:differential_format_id]&.to_s }.compact) }
            end
          end
        end
      end

      # Writes the palette that color indexes name, and the colors that Excel offers as the recent ones.
      #: (XmlBuilder builder, Array[String] indexed, Array[Elements::Color] recent) -> void
      def write_palette(builder, indexed, recent)
        recent = recent.filter_map { |color| color_tag_attrs(color) }
        return if indexed.empty? && recent.empty?

        builder.tag("colors") do |_|
          builder.tag("indexedColors") { |_| indexed.each { |rgb| builder.empty_tag("rgbColor", { rgb: rgb }) } } unless indexed.empty?
          builder.tag("mruColors") { |_| recent.each { |attrs| builder.empty_tag("color", attrs) } } unless recent.empty?
        end
      end

      def preprocess_conditional_formats!
        @sheets.each do |sheet|
          rules = sheet[:conditional_formats]
          next if rules.nil? || rules.empty?

          sheet[:conditional_formats] = rules.map do |rule|
            next rule if rule.respond_to?(:differential_format_id) ? rule.differential_format_id : (rule.is_a?(Hash) && rule[:differential_format_id])

            normalized = rule.is_a?(Hash) ? rule.dup : rule.to_h.dup
            dxf = normalized.delete(:differential_format) || extract_dxf_from_rule!(normalized)
            next normalized if dxf.nil? || dxf.empty?

            dxf_id = if @styles.respond_to?(:differential_formats)
                       # The stylesheet of the workbook is not changed: a format it lacks is kept here and written after its own.
                       target = dxf.is_a?(Elements::DifferentialFormat) ? dxf : Elements::DifferentialFormat.new(**dxf)
                       places = @dxf_places ||= dxf_places(@styles.differential_formats)
                       places[target] ||= begin
                         @added_dxfs << target
                         @styles.differential_formats.size + @added_dxfs.size - 1
                       end
                     else
                       @styles[:differential_formats] ||= []
                       places = @dxf_places ||= dxf_places(@styles[:differential_formats])
                       places[dxf] ||= begin
                         @styles[:differential_formats] << dxf
                         @styles[:differential_formats].size - 1
                       end
                     end
            normalized[:differential_format_id] = dxf_id
            normalized
          end
        end
      end

      # Returns the first place of each differential format in the list.
      #: (Array[untyped] formats) -> Hash[untyped, Integer]
      def dxf_places(formats)
        formats.each_with_index.with_object({}) { |(format, index), places| places[format] ||= index }
      end

      def extract_dxf_from_rule!(rule)
        DslHelpers.extract_dxf_from_rule!(rule)
      end

      # Writes one <xf> of cellXfs, or of cellStyleXfs when style_xf_count is nil. An xfId that
      # points past the written cellStyleXfs is dropped, so it falls back to the first entry.
      def write_xf(builder, format, style_xf_count:)
        format = format.to_h if format.is_a?(Elements::MetadataRecord)
        attrs = {
          numFmtId: format[:number_format_id], fontId: format[:font_id], fillId: format[:fill_id], borderId: format[:border_id]
        }.transform_values { |id| (id || (0 unless @loaded_styles))&.to_s }
        attrs[:xfId] = format[:cell_style_format_id].to_s if style_xf_count && format[:cell_style_format_id] && format[:cell_style_format_id].to_i < style_xf_count
        {
          applyNumberFormat: [format[:apply_number_format], format[:number_format_id].to_i.positive?],
          applyFont: [format[:apply_font], format[:font_id].to_i.positive?],
          applyFill: [format[:apply_fill], format[:fill_id].to_i.positive?],
          applyBorder: [format[:apply_border], format[:border_id].to_i.positive?],
          applyAlignment: [format[:apply_alignment], format[:alignment]],
          applyProtection: [format[:apply_protection], format[:protection]]
        }.each do |name, (given, used)|
          # A style applies a part that it says nothing about, so that what is not given is left out.
          next attrs[name] = given ? "1" : "0" if style_xf_count.nil? && !given.nil?

          attrs[name] = given == false ? "0" : "1" if style_xf_count && (used || given)
        end
        attrs[:quotePrefix] = "1" if format[:quote_prefix]
        attrs[:pivotButton] = "1" if format[:pivot_button]
        return builder.empty_tag("xf", attrs) unless format[:alignment] || format[:protection]

        builder.tag("xf", attrs) do |_|
          if format[:alignment]
            align_attrs = {}
            align_attrs[:horizontal] = Elements::Enums.to_xml(:horizontal_alignment, format[:alignment][:horizontal]) if format[:alignment][:horizontal]
            align_attrs[:vertical] = Elements::Enums.to_xml(:vertical_alignment, format[:alignment][:vertical]) if format[:alignment][:vertical]
            align_attrs[:wrapText] = "1" if format[:alignment][:wrap_text]
            align_attrs[:textRotation] = DslHelpers.stored_text_rotation(format[:alignment][:text_rotation]).to_s if format[:alignment][:text_rotation]
            align_attrs[:indent] = format[:alignment][:indent].to_s if format[:alignment][:indent]
            align_attrs[:relativeIndent] = format[:alignment][:relative_indent].to_s if format[:alignment][:relative_indent]
            align_attrs[:shrinkToFit] = "1" if format[:alignment][:shrink_to_fit]
            align_attrs[:readingOrder] = format[:alignment][:reading_order].to_s if format[:alignment][:reading_order]
            align_attrs[:justifyLastLine] = "1" if format[:alignment][:justify_last_line]
            builder.empty_tag("alignment", align_attrs)
          end
          if format[:protection]
            prot_attrs = {}
            prot_attrs[:locked] = format[:protection][:locked] ? "1" : "0" unless format[:protection][:locked].nil?
            prot_attrs[:hidden] = format[:protection][:hidden] ? "1" : "0" unless format[:protection][:hidden].nil?
            builder.empty_tag("protection", prot_attrs)
          end
        end
      end

      # The other sheets that a reference of +charts+ names, as "Name!$A$1" or "'Name'!$A$1".
      #: (Hash[Symbol, untyped] sheet, Array[Elements::Chart] charts) -> Array[Hash[Symbol, untyped]]
      def chart_source_sheets(sheet, charts)
        references = chart_references(charts)
        return [] if references.empty?

        @sheets.select do |other|
          !other.equal?(sheet) && references.any? { |reference| sheet_reference?(reference, other[:name]) }
        end
      end

      # Gives each object of a drawing a number of its own, as the file format asks for. An object of a
      # loaded file keeps the number it was read with, unless an earlier one has it. The number of an
      # object that a line was connected with is not given to a new one.
      #: (Array[Hash[Symbol, untyped]] parts) -> Array[Hash[Symbol, untyped]]
      def number_drawing_parts(parts)
        kept = parts.select { |part| part[:kind] == :kept }
        connected = kept.flat_map { |part| part[:anchor].connected_ids }.to_h { |id| [id, true] }
        taken = {} #: Hash[untyped, bool]
        kept.each do |part|
          part[:numbers] = part[:anchor].ids.to_h { |id| [id, (id unless taken.key?(id))] }
          part[:numbers].each_value { |id| taken[id] = true if id }
        end
        parts.each do |part|
          id = part[:id]
          next if id.nil?

          taken.key?(id) || (connected.key?(id) && part[:place].nil?) ? part.delete(:id) : taken[id] = true
        end
        written = taken.dup
        free = 1
        next_number = lambda do
          free += 1
          free += 1 while taken.key?(free) || connected.key?(free)
          free
        end
        kept.each do |part|
          part[:numbers].transform_values! { |id| id || next_number.call }
          part[:written] = part[:place] ? written : {}
        end
        parts.each { |part| part[:id] ||= next_number.call unless part[:kind] == :kept }
      end

      # Returns the references of the series of +charts+ whose cells the file has too, without a repeated one.
      #: (Array[Elements::Chart] charts) -> Array[String]
      def chart_references(charts)
        found = {} #: Hash[String, bool]
        charts.each do |chart|
          chart.series.each do |series|
            [series.name, series.categories, series.values, series.bubble_sizes].each { |reference| found[reference] = true if reference&.include?("!") }
          end
        end
        found.keys
      end

      # Gives the cells of +sheet+ to the writer of the charts, under the name of the sheet.
      #: (Xlsxrb::Ooxml::Writer chart_writer, Hash[Symbol, untyped] sheet) -> void
      def add_chart_source_cells(chart_writer, sheet)
        chart_writer.add_source_cells(sheet[:name], SourceCells.new(sheet[:rows] || [], sheet[:cells]) { |value| chart_source_value(value) })
      end

      # The values of the cells of a sheet by their address, as the caches of a chart take them. A row is read when
      # one of its cells is asked for, since most charts name a few of the cells of a sheet.
      class SourceCells
        #: (Array[untyped] rows, Hash[String, untyped]? cells) { (untyped) -> untyped } -> void
        def initialize(rows, cells, &convert)
          @rows = rows
          @cells = cells || {}
          @convert = convert
          @held = {} #: Hash[String, untyped]
          @read = {} #: Hash[Integer, bool]
        end

        #: (String address) -> untyped
        def [](address)
          return @convert.call(@cells[address]) if @cells.key?(address)
          return @held[address] if @held.key?(address)

          number = address[/\d+\z/].to_i
          return if @read.key?(number)

          @read[number] = true
          places[number]&.each { |row| cells_of(row).each { |cell| @held[address_of(cell)] = @convert.call(cell.is_a?(Hash) ? cell[:value] : cell.value) } }
          @held[address]
        end

        #: () -> Integer
        def size
          @size ||= @cells.size + @rows.sum { |row| cells_of(row).size }
        end

        #: () { ([String, untyped]) -> untyped } -> Array[untyped]
        def filter_map(&)
          @rows.reduce({}) { |held, row| held.update(values_of(row)) }.update(@cells.transform_values(&@convert)).filter_map(&)
        end

        private

        # The rows by their number.
        #: () -> Hash[Integer, Array[untyped]]
        def places
          @places ||= @rows.group_by { |row| (cell = cells_of(row).first) ? address_of(cell)[/\d+\z/].to_i : 0 }
        end

        #: (untyped row) -> Array[untyped]
        def cells_of(row)
          (row.is_a?(Hash) ? row[:cells] : row.cells) || []
        end

        #: (untyped cell) -> String
        def address_of(cell)
          cell.is_a?(Hash) ? cell[:ref] : cell.ref
        end

        #: (untyped row) -> Hash[String, untyped]
        def values_of(row)
          cells_of(row).to_h { |cell| [address_of(cell), @convert.call(cell.is_a?(Hash) ? cell[:value] : cell.value)] }
        end
      end
      private_constant :SourceCells

      # Returns the value of a cell as the cache of a chart has it: a date or a time, given or cached by a
      # formula, as the number that the cell is written with.
      #: (untyped value) -> untyped
      def chart_source_value(value)
        held = value.is_a?(Elements::Formula) ? value.cached_value : value
        date1904 = @workbook_properties&.[](:date1904) ? true : false
        case held
        when Time, DateTime then Utils.datetime_to_serial(held, date1904: date1904)
        when Date then Utils.date_to_serial(held, date1904: date1904)
        else value
        end
      end

      def write_dxf_font(builder, font)
        font = font.to_h if font.is_a?(Elements::MetadataRecord)
        font = font.compact
        builder.tag("font") do |_|
          if font.key?(:bold)
            font[:bold] ? builder.empty_tag("b") : builder.empty_tag("b", { val: "0" })
          end
          if font.key?(:italic)
            font[:italic] ? builder.empty_tag("i") : builder.empty_tag("i", { val: "0" })
          end
          if font.key?(:strike)
            font[:strike] ? builder.empty_tag("strike") : builder.empty_tag("strike", { val: "0" })
          end
          %i[outline shadow condense extend].each do |flag|
            next unless font.key?(flag)

            font[flag] ? builder.empty_tag(flag.name) : builder.empty_tag(flag.name, { val: "0" })
          end
          if font[:underline]
            if [true, :single, "single"].include?(font[:underline])
              builder.empty_tag("u")
            else
              mapped_u = Elements::Enums.to_xml(:underline, font[:underline])
              builder.empty_tag("u", { val: mapped_u })
            end
          end
          va_val = font[:vertical_align]
          va_val ||= :superscript if font[:superscript]
          va_val ||= :subscript if font[:subscript]
          if va_val
            mapped_va = Elements::Enums.to_xml(:vertical_align_run, va_val)
            builder.empty_tag("vertAlign", { val: mapped_va })
          end
          # sz, color, and name follow vertAlign in this order, as in CT_Font and Excel's output.
          sz_val = font[:size]
          builder.empty_tag("sz", { val: font_size_text(sz_val) }) if sz_val
          color_attrs = color_tag_attrs(font[:color] || font)
          builder.empty_tag("color", color_attrs) if color_attrs
          builder.empty_tag("name", { val: font[:name] }) if font[:name]
          builder.empty_tag("family", { val: font[:family].to_s }) if font[:family]
          builder.empty_tag("charset", { val: font[:charset].to_s }) if font[:charset]
          builder.empty_tag("scheme", { val: Elements::Enums.to_xml(:font_scheme, font[:scheme]) }) if font[:scheme]
        end
      end

      # The text of an xsd:boolean attribute that was set, false as well as true.
      #: (untyped value) -> String
      def boolean_text(value)
        value ? "1" : "0"
      end

      # The text of a font size. A size without a fraction is written without one ("11"), whether it
      # is the Integer a style was defined with or the Float the same size is read back as.
      #: (untyped size) -> String
      def font_size_text(size)
        size.is_a?(Float) && (size % 1).zero? ? size.to_i.to_s : size.to_s
      end

      # Writes the gradient of a fill, of a cell style as well as of a differential format.
      #: (XmlBuilder builder, untyped gradient) -> void
      def write_gradient_fill(builder, gradient)
        gradient = gradient.to_h
        attributes = { type: Elements::Enums.to_xml(:gradient_type, gradient[:type]), degree: gradient[:degree]&.to_s, left: gradient[:left]&.to_s,
                       right: gradient[:right]&.to_s, top: gradient[:top]&.to_s, bottom: gradient[:bottom]&.to_s }.compact
        stops = gradient[:stops]
        return builder.empty_tag("gradientFill", attributes) if stops.nil? || stops.empty?

        builder.tag("gradientFill", attributes) do |_|
          stops.each do |stop|
            builder.tag("stop", { position: stop[:position].to_s }) do |_|
              color = color_tag_attrs(stop[:color] || stop)
              builder.empty_tag("color", color) if color
            end
          end
        end
      end

      def write_dxf_fill(builder, fill)
        fill = fill.to_h if fill.is_a?(Elements::MetadataRecord)
        return builder.tag("fill") { |_| write_gradient_fill(builder, fill[:gradient]) } if fill[:gradient]

        builder.tag("fill") do |_|
          pattern_attrs = {}
          pattern = Elements::Enums.to_xml(:pattern_type, fill[:pattern_type])
          pattern ||= "solid" if fill[:foreground_color] && !fill[:background_color]
          pattern_attrs[:patternType] = pattern if pattern
          builder.tag("patternFill", pattern_attrs) do |_|
            fg = fill[:foreground_color]
            fg_attrs = color_tag_attrs(fg)
            builder.empty_tag("fgColor", fg_attrs) if fg_attrs
            bg_attrs = color_tag_attrs(fill[:background_color])
            builder.empty_tag("bgColor", bg_attrs) if bg_attrs
          end
        end
      end

      def write_dxf_alignment(builder, alignment)
        alignment = alignment.to_h if alignment.is_a?(Elements::MetadataRecord)
        return if alignment.nil? || alignment.empty?

        align_attrs = {}
        align_attrs[:horizontal] = Elements::Enums.to_xml(:horizontal_alignment, alignment[:horizontal]) if alignment[:horizontal]
        align_attrs[:vertical] = Elements::Enums.to_xml(:vertical_alignment, alignment[:vertical]) if alignment[:vertical]
        align_attrs[:wrapText] = "1" if alignment[:wrap_text]
        align_attrs[:textRotation] = DslHelpers.stored_text_rotation(alignment[:text_rotation]).to_s if alignment[:text_rotation]
        align_attrs[:indent] = alignment[:indent].to_s if alignment[:indent]
        align_attrs[:relativeIndent] = alignment[:relative_indent].to_s if alignment[:relative_indent]
        align_attrs[:shrinkToFit] = "1" if alignment[:shrink_to_fit]
        align_attrs[:readingOrder] = alignment[:reading_order].to_s if alignment[:reading_order]
        align_attrs[:justifyLastLine] = "1" if alignment[:justify_last_line]
        builder.empty_tag("alignment", align_attrs) unless align_attrs.empty?
      end

      def write_dxf_border(builder, border)
        border = border.to_h if border.is_a?(Elements::MetadataRecord)
        return if border.nil? || border.empty?

        border_attrs = {}
        border_attrs[:diagonalUp] = "1" if border[:diagonal_up]
        border_attrs[:diagonalDown] = "1" if border[:diagonal_down]
        border_attrs[:outline] = "0" if border[:outline] == false

        builder.tag("border", border_attrs) do |_|
          %i[start end left right top bottom diagonal vertical horizontal].each do |side|
            side_data = border[side]
            next unless side_data

            tag_attrs = {}
            tag_attrs[:style] = Elements::Enums.to_xml(:border_style, side_data[:style]) if side_data[:style]
            c_attrs = color_tag_attrs(side_data[:color])
            if c_attrs
              builder.tag(side.to_s, tag_attrs) do |_|
                builder.empty_tag("color", c_attrs)
              end
            elsif !tag_attrs.empty?
              builder.empty_tag(side.to_s, tag_attrs)
            else
              builder.empty_tag(side.to_s)
            end
          end
        end
      end

      def write_dxf_protection(builder, protection)
        protection = protection.to_h if protection.is_a?(Elements::MetadataRecord)
        return if protection.nil? || protection.empty?

        prot_attrs = {}
        prot_attrs[:locked] = protection[:locked] ? "1" : "0" unless protection[:locked].nil?
        prot_attrs[:hidden] = protection[:hidden] ? "1" : "0" unless protection[:hidden].nil?
        builder.empty_tag("protection", prot_attrs) unless prot_attrs.empty?
      end

      # : (untyped rgb) -> ::String?
      def format_rgb_hex(rgb)
        return nil unless rgb

        str = rgb.to_s.sub(/^#/, "").strip
        return nil if str.empty?

        case str
        when /\A[0-9a-fA-F]{8}\z/
          str.upcase
        when /\A[0-9a-fA-F]{6}\z/
          "FF#{str.upcase}"
        when /\A[0-9a-fA-F]{3}\z/
          r, g, b = str.chars
          "FF#{r}#{r}#{g}#{g}#{b}#{b}".upcase
        else
          resolved = StyleBuilder.resolve_color(rgb)
          case resolved
          when /\A[0-9a-fA-F]{8}\z/
            resolved.upcase
          when /\A[0-9a-fA-F]{6}\z/
            "FF#{resolved.upcase}"
          end
        end
      end

      # : (untyped spec) -> ::Hash[Symbol, ::String]?
      def color_tag_attrs(spec)
        return nil unless spec

        spec = spec[:color] if spec.is_a?(Hash) && (spec[:color].is_a?(Hash) || spec[:color].is_a?(Elements::Color))
        return nil unless spec

        case spec
        when Elements::Color
          attrs = Utils.color_attributes(spec)
          attrs unless attrs.empty?
        when Hash
          # The color of a font or a border side can be a hex text beside its attributes.
          raw_rgb = spec[:rgb] || (spec[:color] unless spec[:color].is_a?(Hash))
          attrs = Utils.color_attributes({ **spec.slice(:auto, :indexed, :theme, :tint), rgb: (format_rgb_hex(raw_rgb) if raw_rgb) })
          attrs unless attrs.empty?
        when String, Symbol
          fmt = format_rgb_hex(spec)
          fmt ? { rgb: fmt } : nil
        end
      end

      INVALID_XML_CHARS_RE = /[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/
      ESCAPE_RE = /[&<>"']/
      ESCAPE_MAP = { "&" => "&amp;", "<" => "&lt;", ">" => "&gt;", '"' => "&quot;", "'" => "&apos;" }.freeze
      private_constant :INVALID_XML_CHARS_RE, :ESCAPE_RE, :ESCAPE_MAP

      MEDIA_EXTENSION_RE = /\A[A-Za-z0-9]{1,10}\z/
      private_constant :MEDIA_EXTENSION_RE

      # Returns the extension for a media part name. It becomes part of a ZIP entry name, a
      # relationship target, and a content type, so anything but letters and digits is
      # rejected.
      #: (untyped ext) -> String
      def media_extension(ext)
        str = (ext || "png").to_s
        raise ArgumentError, "Invalid image extension: #{str.inspect}. Use letters and digits only, such as \"png\"." unless str.match?(MEDIA_EXTENSION_RE)

        str
      end

      #: (String ext) -> String
      def media_content_type(ext)
        Elements::Image::MIME_TYPES.fetch(ext.to_s.downcase, "application/octet-stream")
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
        # Most text has neither; the checks cost less than encode_xstring's own.
        str = XmlBuilder.encode_xstring(str) if str.include?("_x") || str.match?(INVALID_XML_CHARS_RE)
        str.match?(ESCAPE_RE) ? str.gsub(ESCAPE_RE, ESCAPE_MAP) : str
      end

      def write_shared_strings_xml(zip)
        return if @shared_strings.empty?
        return @shared_strings.write_to(zip) if @shared_strings.is_a?(SharedStringsWriter)

        zip.start_entry("xl/sharedStrings.xml")
        count_str = @shared_strings.size.to_s
        buf = String.new(capacity: 65_536)
        buf << '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        buf << '<sst xmlns="' << SSML_NS << '" count="' << count_str << '" uniqueCount="' << count_str << '">'

        @shared_strings.each do |str|
          if str.is_a?(Xlsxrb::Elements::RichText)
            buf << "<si>"
            str.runs.each do |run|
              # Every attribute of the font, nil where the font does not set it.
              font = run.font&.deconstruct_keys(nil)
              if font
                buf << "<r><rPr>"
                WorksheetWriter::RUN_FONT_FLAGS.each do |key, on, off|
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
                color_attrs = color_tag_attrs(font[:color])
                if color_attrs
                  attrs_str = color_attrs.map { |k, v| %(#{k}="#{escape_xml(v)}") }.join(" ")
                  buf << "<color #{attrs_str}/>"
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
            buf << "</si>"
          else
            text = escape_text(str.to_s)
            buf << (XmlBuilder.outer_space?(text) ? '<si><t xml:space="preserve">' : "<si><t>") << text << "</t></si>"
          end

          if buf.bytesize >= 32_768
            zip.write_data(buf)
            buf.clear
          end
        end

        buf << "</sst>"
        zip.write_data(buf)
        buf.clear
        zip.finish_entry
      end

      def write_worksheet_xml(io, sheet, drawing_rid: nil, picture_rid: nil, sheet_protection: nil,
                              protected_ranges: nil, auto_filter: nil, filter_columns: nil,
                              sort_state: nil, merge_cells: nil, conditional_formats: nil,
                              data_validations: nil, hyperlinks: nil,
                              print_options: nil, page_margins: nil, page_setup: nil,
                              header_footer: nil, row_breaks: nil, col_breaks: nil, column_breaks: nil,
                              cell_watches: nil, ignored_errors: nil, freeze_pane: nil, split_pane: nil,
                              selection: nil, sheet_view: nil, sheet_properties: nil,
                              sheet_format: nil, tables: nil, table_start_rid: nil,
                              legacy_drawing_rid: nil, legacy_drawing_hf_rid: nil,
                              sparkline_groups: nil, phonetic_pr: nil,
                              sheet_calc_pr: nil, what_if: nil)
        date1904 = @workbook_properties&.[](:date1904) ? true : false
        ws = WorksheetWriter.new(io, date1904: date1904)
        ws.start(
          columns: sheet[:columns] || [],
          sheet_properties: sheet_properties,
          freeze_pane: freeze_pane,
          split_pane: split_pane,
          selection: selection,
          sheet_view: sheet_view,
          sheet_format: sheet_format
        )
        if sheet[:rows_tmp_path]
          File.open(sheet[:rows_tmp_path], "rb") do |f|
            while (chunk = f.read(16_384))
              io.write(chunk)
            end
          end
        else
          (sheet[:rows] || []).each do |row|
            if row.is_a?(Hash)
              ws.write_row(row[:index], row[:cells], attrs: row[:attrs] || {}, unmapped: row[:unmapped] || [], sst_index: @shared_strings_index)
            else
              attrs = {}
              attrs[:height] = row.height if row.height
              attrs[:hidden] = true if row.hidden?
              attrs[:custom_height] = row.custom_height? if row.height || row.custom_height?
              attrs[:collapsed] = true if row.collapsed?
              attrs[:outline_level] = row.outline_level if row.outline_level
              style_idx = row.unmapped_data&.[](:style_index) || (row.respond_to?(:style_index) && row.style_index)
              attrs[:style_index] = style_idx if style_idx
              ws.write_row(row.index, row.cells, attrs: attrs, unmapped: row.unmapped_data || [], sst_index: @shared_strings_index, sst: @shared_strings)
            end
          rescue NoMethodError => e
            # A row and its cells are not checked when they are made, so the place of a missing index is looked for here.
            problem = missing_index(row)
            raise problem ? ArgumentError.new("Sheet #{sheet[:name].inspect}: #{problem}") : e
          end
        end
        ws.finish(
          drawing_rid: drawing_rid,
          picture_rid: picture_rid,
          sheet_protection: sheet_protection,
          protected_ranges: protected_ranges,
          auto_filter: auto_filter,
          filter_columns: filter_columns,
          sort_state: sort_state,
          merge_cells: merge_cells,
          conditional_formats: conditional_formats,
          data_validations: data_validations,
          hyperlinks: hyperlinks,
          print_options: print_options,
          page_margins: page_margins,
          page_setup: page_setup,
          header_footer: header_footer,
          row_breaks: row_breaks,
          col_breaks: col_breaks || column_breaks,
          cell_watches: cell_watches,
          ignored_errors: ignored_errors,
          tables: tables,
          table_start_rid: table_start_rid,
          legacy_drawing_rid: legacy_drawing_rid,
          legacy_drawing_hf_rid: legacy_drawing_hf_rid,
          sparkline_groups: sparkline_groups,
          phonetic_pr: phonetic_pr,
          sheet_calc_pr: sheet_calc_pr,
          what_if: what_if
        )
        @dynamic_formulas = true if ws.dynamic_formulas?
      end

      # Says which index of a row or of its cells is nil, or returns nil if all are there.
      #: (untyped row) -> String?
      def missing_index(row)
        return if row.is_a?(Hash)
        return "the index of a row is nil#{" (its first cell is #{row.cells.first.ref})" if row.cells.first&.row_index && row.cells.first.column_index}" if row.index.nil?

        place = row.cells.index { |cell| cell.row_index.nil? || cell.column_index.nil? }
        return unless place

        "row #{row.index}: the #{row.cells[place].column_index.nil? ? "column_index" : "row_index"} of the cell at position #{place} of the row is nil"
      end

      # What the comment of a thread says to applications that do not know threads, and how much it holds.
      THREAD_COMMENT = "[Threaded comment]\n\nThis application shows a thread of comments as this comment. A change to it is not a change to the thread.\n\n"
      THREAD_COMMENT_LENGTH = 16_000
      private_constant :THREAD_COMMENT, :THREAD_COMMENT_LENGTH

      # Adds a comment for the thread of each cell, whose author names the thread. Excel shows no thread
      # without it. A cell has one comment, so a thread on a cell that has another one gets none.
      #: (Hash[Symbol, untyped] sheet) -> void
      def add_thread_comments(sheet)
        guids = Writer.new
        threads = sheet[:threaded_comments].map do |comment|
          comment = comment.to_h
          parent_id = guids.send(:format_guid, comment[:parent_id]) if comment[:parent_id]
          comment.merge(id: guids.send(:format_guid, comment[:id]), parent_id: parent_id)
        end
        comments = [*sheet[:comments]]
        commented = comments.to_h { |comment| [comment.to_h.values_at(:ref, :cell).find(&:itself).to_s.upcase, true] }
        replies = threads.group_by { |comment| comment[:parent_id] }
        replies.fetch(nil, []).each do |comment|
          ref = (comment[:ref] || comment[:cell]).to_s.upcase
          next if commented[ref]

          commented[ref] = true
          texts = [comment, *replies[comment[:id]]].map.with_index { |entry, index| "#{index.zero? ? "Comment" : "Reply"}:\n    #{entry[:text]}" }
          comments << { ref: ref, author: "tc=#{comment[:id]}", text: (THREAD_COMMENT + texts.join("\n"))[0, THREAD_COMMENT_LENGTH] }
        end
        sheet[:comments] = comments
        sheet[:threaded_comments] = threads
      end

      # The attributes of a table that hold a comment, a format, or a style.
      TABLE_FORMAT_ATTRIBUTES = {
        comment: :comment, header_row_differential_format_id: :headerRowDxfId, data_differential_format_id: :dataDxfId, totals_row_differential_format_id: :totalsRowDxfId,
        header_row_border_differential_format_id: :headerRowBorderDxfId, table_border_differential_format_id: :tableBorderDxfId,
        totals_row_border_differential_format_id: :totalsRowBorderDxfId,
        header_row_cell_style: :headerRowCellStyle, data_cell_style: :dataCellStyle, totals_row_cell_style: :totalsRowCellStyle
      }.freeze
      private_constant :TABLE_FORMAT_ATTRIBUTES

      # The names that the tables and the defined names of the workbook have.
      def taken_table_names
        @taken_table_names ||= DslHelpers.taken_table_names(@sheets.flat_map { |sheet| sheet[:tables] || [] }.map(&:to_h), @defined_names.map(&:to_h))
      end

      def build_table_xml(tbl, table_idx, table_id)
        tbl = tbl.to_h if tbl.is_a?(Elements::MetadataRecord)
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        tbl_name = tbl[:name] || DslHelpers.free_table_name(table_idx, taken_table_names)
        t_attrs = {
          xmlns: SSML_NS,
          id: table_id.to_s,
          name: tbl_name,
          displayName: tbl[:display_name] || tbl_name,
          ref: tbl[:ref]
        }
        hrc = tbl[:header_row_count]
        t_attrs[:headerRowCount] = hrc.to_s if hrc && (hrc != 1 || @loaded)
        t_attrs[:totalsRowCount] = tbl[:totals_row_count].to_s if tbl[:totals_row_count]&.positive?
        t_attrs[:totalsRowShown] = tbl[:totals_row_shown] ? "1" : "0" unless tbl[:totals_row_shown].nil?
        TABLE_FORMAT_ATTRIBUTES.each { |key, attribute| t_attrs[attribute] = tbl[key].to_s unless tbl[key].nil? }
        b.open_tag("table", t_attrs)

        # Preserve table autoFilter from loaded tables, or emit by default for new tables unless auto_filter: false or headerless.
        af = tbl[:auto_filter]
        filter_ref = if af.is_a?(Hash) && af[:ref]
                       af[:ref]
                     elsif af != false && hrc != 0
                       DslHelpers.table_filter_ref(tbl[:ref], tbl[:totals_row_count])
                     end
        criteria = tbl[:filter_columns].to_h
        if filter_ref && criteria.empty?
          b.empty_tag("autoFilter", { ref: filter_ref })
        elsif filter_ref
          b.open_tag("autoFilter", { ref: filter_ref })
          criteria.sort_by(&:first).each { |index, filter| WorksheetWriter.write_filter_column(b, index, Elements::FilterColumn.spec_of(index, filter)) }
          b.close_tag("autoFilter")
        end
        WorksheetWriter.write_sort_state(b, tbl[:sort_state].to_h) if tbl[:sort_state]

        # Table columns
        columns = tbl[:columns] || []
        b.open_tag("tableColumns", { count: columns.size.to_s })
        numbers = DslHelpers.own_numbers(columns.map { |col| (col.is_a?(String) || col.is_a?(Symbol) ? {} : col.to_h)[:id] })
        columns.each_with_index do |col, ci|
          col = col.to_h if col.is_a?(Elements::MetadataRecord)
          col_name = if col.is_a?(Hash)
                       col[:name]
                     elsif col.is_a?(Elements::TableColumn)
                       col.name
                     else
                       col
                     end
          col_attrs = { id: numbers.fetch(ci).to_s, name: Utils.file_line_breaks(col_name) }
          calc_formula = nil
          tot_formula = nil
          if col.is_a?(Hash) || col.is_a?(Elements::TableColumn)
            calc_formula = DslHelpers.this_row_references(col[:calculated_column_formula], t_attrs[:displayName].to_s)
            tot_formula = DslHelpers.this_row_references(col[:totals_row_formula], t_attrs[:displayName].to_s)
            trf = col[:totals_row_function] || ("custom" if tot_formula)
            col_attrs[:uniqueName] = col[:unique_name].to_s if col[:unique_name]
            col_attrs[:totalsRowFunction] = Elements::Enums.to_xml(:totals_row_function, trf) if trf
            col_attrs[:totalsRowLabel] = col[:totals_row_label].to_s if col[:totals_row_label]
            col_attrs[:dataDxfId] = col[:data_differential_format_id].to_s if col[:data_differential_format_id]
            col_attrs[:totalsRowDxfId] = col[:totals_row_differential_format_id].to_s if col[:totals_row_differential_format_id]
            col_attrs[:headerRowDxfId] = col[:header_row_differential_format_id].to_s if col[:header_row_differential_format_id]
            col_attrs[:headerRowCellStyle] = col[:header_row_cell_style].to_s if col[:header_row_cell_style]
            col_attrs[:dataCellStyle] = col[:data_cell_style].to_s if col[:data_cell_style]
            col_attrs[:totalsRowCellStyle] = col[:totals_row_cell_style].to_s if col[:totals_row_cell_style]
          end
          if calc_formula || tot_formula
            b.open_tag("tableColumn", col_attrs)
            b.tag("calculatedColumnFormula") { |cb| cb.text(FormulaNames.to_file(calc_formula.to_s)) } if calc_formula
            b.tag("totalsRowFormula") { |tb| tb.text(FormulaNames.to_file(tot_formula.to_s)) } if tot_formula
            b.close_tag("tableColumn")
          else
            b.empty_tag("tableColumn", col_attrs)
          end
        end
        b.close_tag("tableColumns")

        # A table is written with the style it has, which can be none, and one that says nothing with the default style.
        given_style = tbl[:style_info]
        unstyled = given_style == false
        style = case given_style
                when nil, false then {}
                when String, Symbol then { name: given_style.to_s }
                else given_style.to_h
                end

        style_attrs = { name: style[:name] || (DslHelpers::TABLE_STYLE[:name] unless tbl[:id] && given_style) }.compact #: Hash[Symbol, String]

        style_attrs[:showFirstColumn] = style[:show_first_column] ? "1" : "0" unless style[:show_first_column].nil?
        style_attrs[:showLastColumn] = style[:show_last_column] ? "1" : "0" unless style[:show_last_column].nil?
        style_attrs[:showRowStripes] = style.fetch(:show_row_stripes, true) ? "1" : "0"
        style_attrs[:showColumnStripes] = style[:show_column_stripes] ? "1" : "0" unless style[:show_column_stripes].nil?
        b.empty_tag("tableStyleInfo", style_attrs) unless unstyled

        b.close_tag("table")
        io.string
      end

      def build_core_properties_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("cp:coreProperties", {
                     "xmlns:cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
                     "xmlns:dc": "http://purl.org/dc/elements/1.1/",
                     "xmlns:dcterms": "http://purl.org/dc/terms/",
                     "xmlns:dcmitype": "http://purl.org/dc/dcmitype/",
                     "xmlns:xsi": "http://www.w3.org/2001/XMLSchema-instance"
                   })
        b.tag("dc:title") { |_| b.text(@core_properties[:title]) } if @core_properties[:title]
        b.tag("dc:subject") { |_| b.text(@core_properties[:subject]) } if @core_properties[:subject]
        b.tag("dc:creator") { |_| b.text(@core_properties[:creator]) } if @core_properties[:creator]
        b.tag("cp:keywords") { |_| b.text(@core_properties[:keywords]) } if @core_properties[:keywords]
        b.tag("dc:description") { |_| b.text(@core_properties[:description]) } if @core_properties[:description]
        b.tag("cp:lastModifiedBy") { |_| b.text(@core_properties[:last_modified_by]) } if @core_properties[:last_modified_by]
        b.tag("cp:revision") { |_| b.text(@core_properties[:revision]) } if @core_properties[:revision]
        if @core_properties[:created]
          created_val = @core_properties[:created]
          created_str = Utils.property_time(created_val)
          b.tag("dcterms:created", { "xsi:type": "dcterms:W3CDTF" }) { |_| b.text(created_str) }
        end
        if @core_properties[:modified]
          modified_val = @core_properties[:modified]
          modified_str = Utils.property_time(modified_val)
          b.tag("dcterms:modified", { "xsi:type": "dcterms:W3CDTF" }) { |_| b.text(modified_str) }
        end
        b.tag("cp:category") { |_| b.text(@core_properties[:category]) } if @core_properties[:category]
        b.tag("cp:contentStatus") { |_| b.text(@core_properties[:content_status]) } if @core_properties[:content_status]
        b.tag("dc:language") { |_| b.text(@core_properties[:language]) } if @core_properties[:language]
        b.close_tag("cp:coreProperties")
        io.string
      end

      def build_app_properties_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Properties", {
                     xmlns: "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
                     "xmlns:vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
                   })
        app_val = @app_properties[:app_name] || @app_properties[:application]
        b.text_tag("Application", app_val) if app_val
        b.text_tag("AppVersion", @app_properties[:app_version]) if @app_properties[:app_version]
        b.text_tag("DocSecurity", @app_properties[:document_security].to_s) unless @app_properties[:document_security].nil?
        b.text_tag("ScaleCrop", @app_properties[:scale_crop] ? "true" : "false") unless @app_properties[:scale_crop].nil?
        # The schema has no list without entries.
        if @app_properties[:heading_pairs] && !@app_properties[:heading_pairs].empty?
          hp = @app_properties[:heading_pairs]
          b.tag("HeadingPairs") do |_|
            b.tag("vt:vector", { size: (hp.size * 2).to_s, baseType: "variant" }) do |_|
              hp.each do |label, count|
                b.tag("vt:variant") { |_| b.text_tag("vt:lpstr", label.to_s) }
                b.tag("vt:variant") { |_| b.text_tag("vt:i4", count.to_s) }
              end
            end
          end
        end
        if @app_properties[:titles_of_parts] && !@app_properties[:titles_of_parts].empty?
          tp = @app_properties[:titles_of_parts]
          b.tag("TitlesOfParts") do |_|
            b.tag("vt:vector", { size: tp.size.to_s, baseType: "lpstr" }) do |_|
              tp.each { |t| b.text_tag("vt:lpstr", t.to_s) }
            end
          end
        end
        b.text_tag("Manager", @app_properties[:manager]) if @app_properties[:manager]
        b.text_tag("Company", @app_properties[:company]) if @app_properties[:company]
        b.text_tag("LinksUpToDate", @app_properties[:links_up_to_date] ? "true" : "false") unless @app_properties[:links_up_to_date].nil?
        b.text_tag("SharedDoc", @app_properties[:shared_document] ? "true" : "false") unless @app_properties[:shared_document].nil?
        b.text_tag("HyperlinkBase", @app_properties[:hyperlink_base]) if @app_properties[:hyperlink_base]
        b.text_tag("HyperlinksChanged", @app_properties[:hyperlinks_changed] ? "true" : "false") unless @app_properties[:hyperlinks_changed].nil?
        b.close_tag("Properties")
        io.string
      end

      def build_custom_properties_xml
        io = StringIO.new
        b = XmlBuilder.new(io)
        b.declaration
        b.open_tag("Properties", {
                     xmlns: "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
                     "xmlns:vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
                   })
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
        list.each_with_index do |prop, idx|
          prop_attrs = { fmtid: "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", pid: (idx + 2).to_s, name: prop[:name] }
          prop_attrs[:linkTarget] = prop[:link_target].to_s if prop[:link_target]
          b.open_tag("property", prop_attrs)
          case prop[:type]
          when :integer
            b.tag("vt:i4") { |_| b.text(prop[:value].to_s) }
          when :float
            b.tag("vt:r8") { |_| b.text(prop[:value].to_s) }
          when :boolean
            b.tag("vt:bool") { |_| b.text(prop[:value] ? "true" : "false") }
          when :date
            val = prop[:value].respond_to?(:getutc) ? prop[:value].getutc.iso8601 : prop[:value].to_s
            b.tag("vt:filetime") { |_| b.text(val) }
          else
            b.tag("vt:lpwstr") { |_| b.text(prop[:value].to_s) }
          end
          b.close_tag("property")
        end
        b.close_tag("Properties")
        io.string
      end

      # Returns the place of the sheet that +name+ names in Excel, or nil.
      def sheet_place(name)
        DslHelpers.sheet_place(@sheets.map { |sheet| sheet.respond_to?(:name) ? sheet.name : sheet[:name] }, name)
      end

      def resolve_active_tab_index
        active_tab = @workbook_view[:active_sheet_index]
        if active_tab.nil?
          first_vis_idx = @sheets.find_index do |s|
            state = s.respond_to?(:state) ? s.state : s[:state]
            state.nil? || state.to_sym == :visible
          end
          active_tab = first_vis_idx if first_vis_idx&.positive?
        end

        if active_tab.is_a?(String) || active_tab.is_a?(Symbol)
          target_name = active_tab.to_s
          idx = sheet_place(target_name)
          raise ArgumentError, "Active sheet '#{target_name}' not found" if idx.nil?

          active_tab = idx
        end

        if active_tab
          target_sheet = @sheets[active_tab]
          raise ArgumentError, "Active sheet index #{active_tab} out of bounds" if target_sheet.nil?

          state = target_sheet.respond_to?(:state) ? target_sheet.state : target_sheet[:state]
          if state && state.to_sym != :visible
            name = target_sheet.respond_to?(:name) ? target_sheet.name : target_sheet[:name]
            raise ArgumentError, "Cannot set hidden sheet '#{name}' as active sheet"
          end
        end

        active_tab
      end

      def resolve_first_sheet_index
        first_sheet = @workbook_view[:first_sheet_index]
        return nil if first_sheet.nil?

        if first_sheet.is_a?(String) || first_sheet.is_a?(Symbol)
          target_name = first_sheet.to_s
          idx = sheet_place(target_name)
          raise ArgumentError, "First sheet '#{target_name}' not found" if idx.nil?

          first_sheet = idx
        end

        if first_sheet
          target_sheet = @sheets[first_sheet]
          raise ArgumentError, "First sheet index #{first_sheet} out of bounds" if target_sheet.nil?
        end

        first_sheet
      end

      def header_image_size(image, data)
        width, height = %i[width height].map { |name| image.respond_to?(name) ? image.public_send(name) : (image[name] if image.is_a?(Hash)) }
        width, height = DslHelpers.header_image_size(data, width: width, height: height)
        "width:#{width.to_s.delete_suffix(".0")}pt;height:#{height.to_s.delete_suffix(".0")}pt"
      end

      def build_vml_hf_drawing_xml(shapes)
        XmlBuilder.build do |xml|
          xml.tag(
            "xml",
            {
              "xmlns:v": "urn:schemas-microsoft-com:vml",
              "xmlns:o": "urn:schemas-microsoft-com:office:office",
              "xmlns:x": "urn:schemas-microsoft-com:office:excel"
            }
          ) do
            xml.tag("o:shapelayout", { "v:ext": "edit" }) do
              xml.empty_tag("o:idmap", { "v:ext": "edit", data: 1 })
            end
            xml.tag(
              "v:shapetype",
              {
                id: "_x0000_t75",
                coordsize: "21600,21600",
                "o:spt": 75,
                "o:preferrelative": "t",
                path: "m@4@5l@4@11@9@11@9@5xe",
                filled: "f",
                stroked: "f"
              }
            ) do
              xml.empty_tag("v:stroke", { joinstyle: "miter" })
              xml.tag("v:formulas") do
                [
                  "if lineDrawn pixelLineWidth 0",
                  "sum @0 1 0",
                  "sum 0 0 @1",
                  "prod @2 1 2",
                  "prod @3 21600 pixelWidth",
                  "prod @3 21600 pixelHeight",
                  "sum @0 0 1",
                  "prod @6 1 2",
                  "prod @7 21600 pixelWidth",
                  "sum @8 21600 0",
                  "prod @7 21600 pixelHeight",
                  "sum @10 21600 0"
                ].each { |eqn| xml.empty_tag("v:f", { eqn: eqn }) }
              end
              xml.empty_tag("v:path", { "o:extrusionok": "f", gradientshapeok: "t", "o:connecttype": "rect" })
              xml.empty_tag("o:lock", { "v:ext": "edit", aspectratio: "t" })
            end

            shapes.each_with_index do |shape, idx|
              xml.tag(
                "v:shape",
                {
                  id: Elements::Enums.to_xml(:header_footer_position, shape[:position]),
                  "o:spid": "_x0000_s#{1025 + idx}",
                  type: "#_x0000_t75",
                  style: "position:absolute;margin-left:0;margin-top:0;#{shape[:size]};z-index:#{idx + 1}"
                }
              ) do
                xml.empty_tag("v:imagedata", { "o:relid": shape[:rel_id], "o:title": shape[:title] })
                xml.empty_tag("o:lock", { "v:ext": "edit", rotation: "t" })
              end
            end
          end
        end
      end
    end
  end
end
