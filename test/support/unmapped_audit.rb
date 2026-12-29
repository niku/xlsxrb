# frozen_string_literal: true

require "json"
require "rexml/parsers/sax2parser"
require "rexml/sax2listener"
require "xlsxrb"

module Xlsxrb
  module Audit
    # Scans a corpus of .xlsx files for unrecognized ZIP parts, <extLst> extension URIs,
    # unknown XML top-level elements, and unmapped_data keys left after Xlsxrb.load.
    module UnmappedAudit
      KNOWN_PART_PATTERNS = [
        /\A\[Content_Types\]\.xml\z/,
        %r{\A_rels/\.rels\z},
        %r{\AdocProps/(?:core|app|custom)\d*\.xml\z},
        %r{\Apackage/services/metadata/core-properties/.+\.psmdcp\z},
        %r{\Axl/workbook\.xml\z},
        %r{\Axl/_rels/workbook\.xml\.rels\z},
        %r{\Axl/styles\.xml\z},
        %r{\Axl/sharedStrings\.xml\z},
        %r{\Axl/calcChain\.xml\z},
        %r{\Axl/theme/theme\d*\.xml\z},
        %r{\Axl/worksheets/sheet\d*\.xml\z},
        %r{\Axl/worksheets/_rels/sheet\d*\.xml\.rels\z},
        %r{\Axl/tables/table\d+\.xml\z},
        %r{\Axl/drawings/(?:worksheet)?drawing\d*\.xml\z},
        %r{\Axl/drawings/_rels/drawing\d+\.xml\.rels\z},
        %r{\Axl/drawings/vmlDrawing\d*\.vml\z}i,
        %r{\Axl/printerSettings/printerSettings\d*\.bin\z}i,
        %r{\Axl/(?:drawings/)?charts/chart\d+\.xml\z},
        %r{\Axl/(?:drawings/)?charts/_rels/chart\d+\.xml\.rels\z},
        %r{\Axl/comments\d+\.xml\z},
        %r{\Axl/threadedComments/threadedComment\d+\.xml\z},
        %r{\Axl/persons/person\d*\.xml\z},
        %r{\Axl/media/.+\z},
        %r{\Axl/pivotTables/pivotTable\d*\.xml\z},
        %r{\Axl/pivotTables/_rels/pivotTable\d*\.xml\.rels\z},
        %r{\A(?:xl/)?pivotCache/pivotCacheDefinition\d+\.xml\z},
        %r{\A(?:xl/)?pivotCache/_rels/pivotCacheDefinition\d+\.xml\.rels\z},
        %r{\A(?:xl/)?pivotCache/pivotCacheRecords\d+\.xml\z},
        %r{\Axl/external(?:Links|References)/external(?:Link|Reference)\d+\.xml\z},
        %r{\Axl/external(?:Links|References)/_rels/external(?:Link|Reference)\d+\.xml\.rels\z}
      ].freeze

      KNOWN_EXT_URIS = [
        "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" # x14:sparklineGroups
      ].freeze

      KNOWN_ROOT_CHILDREN = {
        "workbook" => %w[
          fileVersion fileSharing workbookPr workbookProtection bookViews sheets
          functionGroups definedNames calcPr oleSize customWorkbookViews pivotCaches
          externalReferences smartTagPr smartTagTypes webPublishing fileRecoveryPr
          webPublishObjects extLst
        ].freeze,
        "worksheet" => %w[
          sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr
          sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate
          customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations
          hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks
          customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing
          legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst
        ].freeze,
        "styleSheet" => %w[
          numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs
          tableStyles colors extLst
        ].freeze
      }.freeze

      STRUCTURED_WORKBOOK_KEYS = %i[external_links theme workbook_attributes
                                    facade defined_names workbook_properties workbook_view calculation_properties
                                    core_properties app_properties workbook_protection custom_properties].freeze

      STRUCTURED_SHEET_KEYS = %i[
        facade charts data_validations conditional_formats hyperlinks comments
        images tables shapes sparkline_groups pivot_tables freeze_pane split_pane
        selection page_setup page_margins header_footer print_options
        sheet_protection sheet_view sheet_properties sheet_format row_breaks
        column_breaks protected_ranges cell_watches ignored_errors
        phonetic_properties sheet_calculation_properties background_image scenarios data_consolidate
        threaded_comments outline_properties filter_columns sort_state
        header_footer_images auto_filter print_area print_titles merged_cells
      ].freeze

      # SAX2 listener collecting unknown root children and <ext uri="..."> elements.
      class XmlAuditListener
        include REXML::SAX2Listener

        attr_reader :unknown_elements, :ext_uris

        def initialize
          @depth = 0
          @root_name = nil
          @unknown_elements = []
          @ext_uris = []
        end

        def start_element(_uri, localname, _qname, attributes)
          @depth += 1
          if @depth == 1
            @root_name = localname
          elsif @depth == 2 && @root_name
            known = KNOWN_ROOT_CHILDREN[@root_name]
            @unknown_elements << "#{@root_name}/#{localname}" if known && !known.include?(localname)
          end

          return unless localname == "ext"

          ext_uri = attributes["uri"]
          @ext_uris << ext_uri if ext_uri && !ext_uri.empty? && !KNOWN_EXT_URIS.include?(ext_uri)
        end

        def end_element(_uri, _localname, _qname)
          @depth -= 1
        end
      end

      module_function

      def scan(corpus_dirs = ["test/fixtures"])
        corpus = collect_corpus_files(corpus_dirs)
        report = {
          scanned_files: 0,
          skipped_encrypted: 0,
          skipped_regressions: corpus[:skipped_regressions],
          errors: [],
          unknown_parts: {},
          unknown_ext_uris: {},
          unknown_xml_elements: {},
          element_unmapped: {}
        }

        corpus[:files].each do |path|
          scan_file(path, report)
        end

        finalize_report(report)
      end

      def collect_xlsx_files(corpus_dirs)
        collect_corpus_files(corpus_dirs)[:files]
      end

      def collect_corpus_files(corpus_dirs)
        files = []
        skipped_regressions = 0

        Array(corpus_dirs).each do |entry|
          expanded = File.expand_path(entry)
          if File.directory?(expanded)
            explicit_regressions = File.basename(expanded) == "regressions"
            Dir.glob(File.join(expanded, "**", "*.xlsx")).each do |path|
              if !explicit_regressions && regression_fixture_path?(expanded, path)
                skipped_regressions += 1
              else
                files << path
              end
            end
          elsif File.file?(expanded)
            files << expanded
          end
        end

        { files: files.uniq.sort, skipped_regressions: skipped_regressions }
      end

      def regression_fixture_path?(base_dir, path)
        prefix = "#{File.expand_path(base_dir)}/"
        rel = File.expand_path(path).delete_prefix(prefix)
        File.dirname(rel).split(File::SEPARATOR).include?("regressions")
      end

      def scan_file(path, report)
        if encrypted_file?(path)
          report[:skipped_encrypted] += 1
          return
        end

        report[:scanned_files] += 1
        scan_zip_and_xml(path, report)
        scan_loaded_workbook(path, report)
      rescue StandardError => e
        report[:errors] << { file: path, error: "#{e.class}: #{e.message}" }
      end

      def encrypted_file?(path)
        header = File.binread(path, 8)
        return false unless header && Ooxml::Cfb::Reader.cfb?(header)

        Ooxml::Crypto.encrypted?(File.binread(path))
      end

      def scan_zip_and_xml(path, report)
        Ooxml::ZipReader.open(path) do |zip|
          zip.each_entry do |entry_name, entry_data|
            record_hit(report[:unknown_parts], normalize_part_name(entry_name), path) unless known_part?(entry_name)

            next unless xml_audit_target?(entry_name)

            xml_bytes = entry_data.respond_to?(:read) ? entry_data.read : entry_data
            audit_xml_entry(xml_bytes, path, report)
          end
        end
      end

      def known_part?(entry_name)
        normalized = entry_name.tr("\\", "/")
        KNOWN_PART_PATTERNS.any? { |pattern| pattern.match?(normalized) }
      end

      def normalize_part_name(entry_name)
        entry_name.tr("\\", "/").gsub(/\d+/, "N")
      end

      def xml_audit_target?(entry_name)
        entry_name == "xl/workbook.xml" ||
          entry_name == "xl/styles.xml" ||
          entry_name.match?(%r{\Axl/worksheets/sheet\d+\.xml\z})
      end

      def audit_xml_entry(xml_bytes, path, report)
        listener = XmlAuditListener.new
        parser = Ooxml::XmlParser.sax2_parser(xml_bytes)
        parser.listen(listener)
        parser.parse

        listener.unknown_elements.each do |tag|
          record_hit(report[:unknown_xml_elements], tag, path)
        end
        listener.ext_uris.each do |uri|
          record_hit(report[:unknown_ext_uris], uri, path)
        end
      rescue StandardError
        nil
      end

      def scan_loaded_workbook(path, report)
        wb = Xlsxrb.load(path)
        collect_unmapped_hash(wb.unmapped_data, "workbook", STRUCTURED_WORKBOOK_KEYS, path, report)

        wb.sheets.each do |sheet|
          collect_unmapped_hash(sheet.unmapped_data, "sheet", STRUCTURED_SHEET_KEYS, path, report)
          sheet.columns.each { |col| collect_unmapped_hash(col.unmapped_data, "column", [], path, report) }
          sheet.images.each { |img| collect_unmapped_hash(img.unmapped_data, "image", [], path, report) }
          sheet.rows.each do |row|
            collect_unmapped_hash(row.unmapped_data, "row", [], path, report)
            row.cells.each { |cell| collect_unmapped_hash(cell.unmapped_data, "cell", [], path, report) }
          end
        end
      end

      def collect_unmapped_hash(hash, scope, ignored_keys, path, report)
        return unless hash.is_a?(Hash) && !hash.empty?

        hash.each_key do |key|
          next if ignored_keys.include?(key)

          record_hit(report[:element_unmapped], "#{scope}:#{key}", path)
        end
      end

      def record_hit(bucket, key, path)
        entry = bucket[key] ||= { count: 0, files: [] }
        entry[:count] += 1
        entry[:files] << path if entry[:files].size < 3 && !entry[:files].include?(path)
      end

      def finalize_report(report)
        %i[unknown_parts unknown_ext_uris unknown_xml_elements element_unmapped].each do |section|
          report[section] = report[section]
                            .sort_by { |key, info| [-info[:count], key] }
                            .to_h
        end
        report
      end

      def format_markdown(report)
        lines = [
          "# OOXML Unmapped Data Audit",
          "",
          "- Scanned files: #{report[:scanned_files]}",
          "- Skipped encrypted files: #{report[:skipped_encrypted]}",
          ("- Skipped regression fixtures: #{report[:skipped_regressions]}" if report[:skipped_regressions]&.positive?),
          "- Load errors: #{report[:errors].size}",
          ""
        ].compact

        sections = [
          ["Unknown ZIP Parts", report[:unknown_parts]],
          ["Unrecognized <ext> URIs", report[:unknown_ext_uris]],
          ["Unknown Root XML Elements", report[:unknown_xml_elements]],
          ["Element unmapped_data Keys", report[:element_unmapped]]
        ]

        sections.each do |title, items|
          lines << "## #{title}"
          if items.empty?
            lines << "(none)"
          else
            lines << "| Key | Count | Sample Files |"
            lines << "| :--- | :---: | :--- |"
            items.each do |key, info|
              lines << "| `#{key}` | #{info[:count]} | #{info[:files].join(", ")} |"
            end
          end
          lines << ""
        end

        if report[:errors].any?
          lines << "## Load Errors"
          report[:errors].each do |err|
            lines << "- `#{err[:file]}`: #{err[:error]}"
          end
          lines << ""
        end

        lines.join("\n")
      end

      def format_json(report)
        JSON.pretty_generate(report)
      end
    end
  end
end
