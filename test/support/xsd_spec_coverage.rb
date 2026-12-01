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

            types_report << {
              schema: schema_name,
              complex_type: type_name,
              elements: summarize_coverage(elements, read_tokens, write_tokens),
              attributes: summarize_coverage(attributes, read_tokens, write_tokens)
            }
          end
        end

        {
          summary: build_summary(types_report),
          types: types_report
        }
      end

      def format_markdown(report)
        lines = []
        summary = report[:summary]
        lines << "# ECMA-376 XSD Specification Coverage"
        lines << ""
        lines << "- Complex types scanned: #{summary[:types_count]}"
        lines << "- Elements: read #{summary[:elements][:read]}/#{summary[:elements][:total]}, write #{summary[:elements][:write]}/#{summary[:elements][:total]}, both #{summary[:elements][:both]}/#{summary[:elements][:total]}"
        lines << "- Attributes: read #{summary[:attributes][:read]}/#{summary[:attributes][:total]}, write #{summary[:attributes][:write]}/#{summary[:attributes][:total]}, both #{summary[:attributes][:both]}/#{summary[:attributes][:total]}"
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
          src.scan(/%w\(([^)]+)\)|%w\[([^\]]+)\]/m) do |paren, bracket|
            extract_identifiers(paren || bracket, tokens)
          end
          src.scan(/\b([A-Za-z_][A-Za-z0-9_]*):(?!=)/) do |sym_key|
            tokens[sym_key[0]] = true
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

      def summarize_coverage(names, read_tokens, write_tokens)
        read_hit = []
        write_hit = []
        both_hit = []
        missing_read = []
        missing_write = []
        missing_both = []

        names.each do |name|
          r = read_tokens.key?(name)
          w = write_tokens.key?(name)
          read_hit << name if r
          write_hit << name if w
          both_hit << name if r && w
          missing_read << name unless r
          missing_write << name unless w
          missing_both << name if !r && !w
        end

        {
          total: names.size,
          read: read_hit.size,
          write: write_hit.size,
          both: both_hit.size,
          missing_read: missing_read,
          missing_write: missing_write,
          missing_both: missing_both
        }
      end

      def build_summary(types_report)
        el_total = types_report.sum { |t| t[:elements][:total] }
        el_read = types_report.sum { |t| t[:elements][:read] }
        el_write = types_report.sum { |t| t[:elements][:write] }
        el_both = types_report.sum { |t| t[:elements][:both] }
        at_total = types_report.sum { |t| t[:attributes][:total] }
        at_read = types_report.sum { |t| t[:attributes][:read] }
        at_write = types_report.sum { |t| t[:attributes][:write] }
        at_both = types_report.sum { |t| t[:attributes][:both] }

        {
          types_count: types_report.size,
          elements: { total: el_total, read: el_read, write: el_write, both: el_both },
          attributes: { total: at_total, read: at_read, write: at_write, both: at_both }
        }
      end
    end
  end
end
