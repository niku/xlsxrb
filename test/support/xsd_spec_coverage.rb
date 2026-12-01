# frozen_string_literal: true

require "json"
require "nokogiri"

module Xlsxrb
  module Audit
    # Compares ECMA-376 XSD schema elements and attributes against tokens referenced
    # in `lib/xlsxrb/ooxml/` Reader parsers and Writer serializers.
    module XsdSpecCoverage
      XSD_NS = { "xsd" => "http://www.w3.org/2001/XMLSchema" }.freeze

      CORE_COMPLEX_TYPES = {
        "sml.xsd" => %w[
          CT_Workbook CT_Worksheet CT_Row CT_Cell CT_Stylesheet
          CT_Font CT_Fill CT_Border CT_Xf CT_Table
          CT_AutoFilter CT_FilterColumn CT_DataValidation CT_CfRule
          CT_PageSetup CT_PageMargins CT_HeaderFooter CT_PrintOptions
          CT_SheetPr CT_SheetView CT_SheetFormatPr CT_SheetProtection
          CT_WorkbookPr CT_WorkbookProtection CT_DefinedName CT_Hyperlink
          CT_Comment CT_PivotTableDefinition
        ].map(&:freeze).freeze,
        "dml-chart.xsd" => %w[CT_Chart CT_PlotArea].map(&:freeze).freeze,
        "dml-spreadsheetDrawing.xsd" => %w[CT_TwoCellAnchor].map(&:freeze).freeze,
        "shared-documentPropertiesExtended.xsd" => %w[CT_Properties].map(&:freeze).freeze,
        "shared-documentPropertiesCustom.xsd" => %w[CT_Property].map(&:freeze).freeze
      }.transform_values(&:freeze).freeze

      SCAN_SCHEMAS = CORE_COMPLEX_TYPES.keys.map(&:freeze).freeze

      READER_FILE_PATTERNS = [
        %r{/ooxml/reader\.rb\z},
        %r{/ooxml/reader/},
        %r{/ooxml/.*_parser\.rb\z}
      ].freeze

      WRITER_FILE_PATTERNS = [
        %r{/ooxml/writer\.rb\z},
        %r{/ooxml/writer/},
        %r{/ooxml/.*_writer\.rb\z},
        %r{/ooxml/xml_builder\.rb\z}
      ].freeze

      # Out-of-scope ECMA-376 definitions excluded under docs/SPEC_SOURCES.md (Word/PowerPoint properties and legacy/ActiveX/OLE features).
      OUT_OF_SCOPE = {
        "CT_Workbook" => {
          elements: %w[customWorkbookViews functionGroups oleSize smartTagPr smartTagTypes webPublishObjects webPublishing].map(&:freeze).freeze,
          attributes: [].freeze
        }.freeze,
        "CT_Worksheet" => {
          elements: %w[controls customProperties customSheetViews drawingHF oleObjects smartTags webPublishItems].map(&:freeze).freeze,
          attributes: [].freeze
        }.freeze,
        "CT_Properties" => {
          elements: %w[Characters CharactersWithSpaces DigSig HLinks HiddenSlides Lines MMClips Notes Pages Paragraphs PresentationFormat Slides Template TotalTime Words].map(&:freeze).freeze,
          attributes: [].freeze
        }.freeze
      }.transform_keys(&:freeze).freeze

      # Container wrappers whose child elements/attributes are parsed in SAX listeners, or constant XML plumbing attributes.
      NON_ACTIONABLE_READ_TOKENS = {
        elements: %w[
          bookViews definedNames extLst externalReferences pivotCaches
          cellWatches ignoredErrors legacyDrawing mergeCells picture
          protectedRanges tableParts tableColumns
        ].map(&:freeze).freeze,
        attributes: %w[customFormat workbookViewId fmtid pid].map(&:freeze).freeze
      }.freeze

      module_function

      def analyze(xsd_dir: "test/fixtures/xsd", lib_ooxml_dir: "lib/xlsxrb/ooxml", all_types: false)
        ruby_files = Dir.glob(File.join(lib_ooxml_dir, "**", "*.rb"))
        reader_files = ruby_files.select { |path| READER_FILE_PATTERNS.any? { |pat| pat.match?(path) } }
        writer_files = ruby_files.select { |path| WRITER_FILE_PATTERNS.any? { |pat| pat.match?(path) } }

        read_tokens = collect_tokens(reader_files)
        write_tokens = collect_tokens(writer_files)

        types_report = []
        schema_files = all_types ? Dir.glob(File.join(xsd_dir, "*.xsd")).map { |p| File.basename(p) }.sort : SCAN_SCHEMAS

        schema_files.each do |schema_name|
          schema_path = File.join(xsd_dir, schema_name)
          next unless File.exist?(schema_path)

          doc = Nokogiri::XML(File.read(schema_path, encoding: Encoding::UTF_8))
          target_types = if all_types
                           doc.xpath("//xsd:complexType[@name]/@name", XSD_NS).map(&:value)
                         else
                           CORE_COMPLEX_TYPES.fetch(schema_name, [])
                         end

          target_types.each do |type_name|
            ct_node = doc.at_xpath("//xsd:complexType[@name='#{type_name}']", XSD_NS)
            next unless ct_node

            elements = extract_names(ct_node, "element")
            attributes = extract_names(ct_node, "attribute")
            next if elements.empty? && attributes.empty?

            scope = OUT_OF_SCOPE[type_name] || {}
            types_report << {
              schema: schema_name,
              complex_type: type_name,
              elements: summarize_coverage(elements, read_tokens, write_tokens, out_of_scope: scope[:elements] || []),
              attributes: summarize_coverage(attributes, read_tokens, write_tokens, out_of_scope: scope[:attributes] || [])
            }
          end
        end

        {
          summary: build_summary(types_report),
          types: types_report,
          recommended_targets: build_recommended_targets(types_report)
        }
      end

      def format_markdown(report)
        lines = []
        summary = report[:summary]
        lines << "# ECMA-376 XSD Specification Coverage"
        lines << ""
        lines << "- Complex types scanned: #{summary[:types_count]}"
        lines << "- Elements: read #{summary[:elements][:read]}/#{summary[:elements][:total]}, write #{summary[:elements][:write]}/#{summary[:elements][:total]}, both #{summary[:elements][:both]}/#{summary[:elements][:total]} (out-of-scope excluded: #{summary[:elements][:out_of_scope]})"
        lines << "- Attributes: read #{summary[:attributes][:read]}/#{summary[:attributes][:total]}, write #{summary[:attributes][:write]}/#{summary[:attributes][:total]}, both #{summary[:attributes][:both]}/#{summary[:attributes][:total]} (out-of-scope excluded: #{summary[:attributes][:out_of_scope]})"
        lines << ""
        lines << "| Schema | ComplexType | Elements (R/W/Total) | Attrs (R/W/Total) | Unimplemented Elements |"
        lines << "| :--- | :--- | :---: | :---: | :--- |"

        report[:types].each do |entry|
          el = entry[:elements]
          at = entry[:attributes]
          missing = el[:missing_both].first(6).join(", ")
          missing << (el[:missing_both].size > 6 ? ", +#{el[:missing_both].size - 6} more" : "")
          lines << "| #{entry[:schema]} | #{entry[:complex_type]} | #{el[:read]}/#{el[:write]}/#{el[:total]} | #{at[:read]}/#{at[:write]}/#{at[:total]} | #{missing} |"
        end

        lines << ""
        lines << "## Recommended Next Targets"
        lines << ""
        targets = report[:recommended_targets] || []
        if targets.empty?
          lines << "(none)"
        else
          lines << "| Tier | Category | Schema | ComplexType | Kind | Name | Status |"
          lines << "| :---: | :--- | :--- | :--- | :--- | :--- | :--- |"
          targets.each do |target|
            lines << "| #{target[:tier]} | #{target[:category]} | #{target[:schema]} | #{target[:complex_type]} | #{target[:kind]} | #{target[:name]} | #{target[:status]} |"
          end
        end

        "#{lines.join("\n")}\n"
      end

      def format_json(report)
        JSON.pretty_generate(report)
      end

      def extract_names(ct_node, node_kind)
        ct_node.xpath(".//xsd:#{node_kind}[@name]", XSD_NS)
               .map { |node| node["name"].to_s }
               .uniq
               .sort
      end

      def collect_tokens(files)
        tokens = {}
        files.each do |path|
          src = File.read(path, encoding: Encoding::UTF_8)
          src.scan(/"([^"\n\\]{1,120})"|'([^'\n\\]{1,120})'/) do |dbl, sgl|
            fragment = dbl || sgl
            extract_identifiers(fragment, tokens)
          end
          src.scan(/%[wi]\(([^)]+)\)|%[wi]\[([^\]]+)\]/m) do |paren, bracket|
            extract_identifiers(paren || bracket, tokens)
          end
          src.scan(/\b([A-Za-z_][A-Za-z0-9_]*):(?!=)/) do |sym_key|
            tokens[sym_key[0]] = true
          end
          src.scan(/(?<!:):([A-Za-z_][A-Za-z0-9_]*)\b/) do |sym_lit|
            tokens[sym_lit[0]] = true
          end
        end
        tokens
      end

      def extract_identifiers(fragment, tokens)
        fragment.scan(/[A-Za-z_][A-Za-z0-9_:-]*/) do |word|
          bare = word.include?(":") ? word.split(":").last : word
          tokens[word] = true
          tokens[bare] = true if bare && !bare.empty?
        end
      end

      def summarize_coverage(names, read_tokens, write_tokens, out_of_scope: [])
        excluded = names & out_of_scope
        in_scope = names - excluded

        read_hit = []
        write_hit = []
        both_hit = []
        read_only = []
        write_only = []
        missing_read = []
        missing_write = []
        missing_both = []

        in_scope.each do |name|
          r = read_tokens.key?(name)
          w = write_tokens.key?(name)
          read_hit << name if r
          write_hit << name if w
          both_hit << name if r && w
          read_only << name if r && !w
          write_only << name if !r && w
          missing_read << name unless r
          missing_write << name unless w
          missing_both << name if !r && !w
        end

        {
          total: in_scope.size,
          read: read_hit.size,
          write: write_hit.size,
          both: both_hit.size,
          read_only: read_only,
          write_only: write_only,
          missing_read: missing_read,
          missing_write: missing_write,
          missing_both: missing_both,
          out_of_scope: excluded,
          total_with_out_of_scope: names.size
        }
      end

      def build_summary(types_report)
        el_total = types_report.sum { |t| t[:elements][:total] }
        el_read = types_report.sum { |t| t[:elements][:read] }
        el_write = types_report.sum { |t| t[:elements][:write] }
        el_both = types_report.sum { |t| t[:elements][:both] }
        el_excluded = types_report.sum { |t| t[:elements][:out_of_scope].size }
        at_total = types_report.sum { |t| t[:attributes][:total] }
        at_read = types_report.sum { |t| t[:attributes][:read] }
        at_write = types_report.sum { |t| t[:attributes][:write] }
        at_both = types_report.sum { |t| t[:attributes][:both] }
        at_excluded = types_report.sum { |t| t[:attributes][:out_of_scope].size }

        {
          types_count: types_report.size,
          elements: { total: el_total, read: el_read, write: el_write, both: el_both, out_of_scope: el_excluded },
          attributes: { total: at_total, read: at_read, write: at_write, both: at_both, out_of_scope: at_excluded }
        }
      end

      def build_recommended_targets(types_report)
        targets = []

        types_report.each do |entry|
          { elements: "element", attributes: "attribute" }.each do |bucket_key, kind_label|
            bucket = entry[bucket_key]
            ignored_write_only = NON_ACTIONABLE_READ_TOKENS[bucket_key]

            bucket[:read_only].each do |name|
              targets << {
                tier: 1,
                category: "read_write_asymmetry",
                schema: entry[:schema],
                complex_type: entry[:complex_type],
                kind: kind_label,
                name: name,
                status: "read_only"
              }
            end

            bucket[:write_only].each do |name|
              next if ignored_write_only.include?(name)

              targets << {
                tier: 1,
                category: "read_write_asymmetry",
                schema: entry[:schema],
                complex_type: entry[:complex_type],
                kind: kind_label,
                name: name,
                status: "write_only"
              }
            end

            bucket[:missing_both].each do |name|
              targets << {
                tier: 2,
                category: "unimplemented_in_scope",
                schema: entry[:schema],
                complex_type: entry[:complex_type],
                kind: kind_label,
                name: name,
                status: "missing_both"
              }
            end
          end
        end

        targets.sort_by { |t| [t[:tier], t[:schema], t[:complex_type], t[:kind], t[:name]] }
      end
    end
  end
end
