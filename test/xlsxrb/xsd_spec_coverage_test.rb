# frozen_string_literal: true

require "test_helper"
require "json"
require_relative "../support/xsd_spec_coverage"

class XsdSpecCoverageTest < Test::Unit::TestCase
  def test_analyze_reports_core_spreadsheet_types_and_missing_elements
    report = Xlsxrb::Audit::XsdSpecCoverage.analyze(
      xsd_dir: File.expand_path("../fixtures/xsd", __dir__),
      lib_ooxml_dir: File.expand_path("../../lib/xlsxrb/ooxml", __dir__)
    )

    summary = report[:summary]
    assert_operator(summary[:types_count], :>=, 25)
    assert_operator(summary[:elements][:total], :>, 50)
    assert_operator(summary[:elements][:both], :>, 20)
    assert_operator(summary[:attributes][:total], :>, 50)

    by_type = report[:types].to_h { |entry| [entry[:complex_type], entry] }
    %w[CT_Workbook CT_Worksheet CT_Row CT_Cell CT_Stylesheet].each do |type_name|
      assert_includes(by_type.keys, type_name)
    end

    worksheet = by_type.fetch("CT_Worksheet")
    refute_includes(worksheet[:elements][:missing_read], "sheetData")
    refute_includes(worksheet[:elements][:missing_write], "sheetData")
    refute_includes(worksheet[:elements][:missing_both], "mergeCells")
    refute_includes(worksheet[:elements][:missing_both], "autoFilter")
    refute_includes(worksheet[:elements][:missing_both], "hyperlinks")
    refute_includes(worksheet[:elements][:missing_both], "tableParts")
    assert_operator(worksheet[:elements][:missing_both].size, :>, 0)

    markdown = Xlsxrb::Audit::XsdSpecCoverage.format_markdown(report)
    assert_includes(markdown, "# ECMA-376 XSD Specification Coverage")
    assert_includes(markdown, "| sml.xsd | CT_Worksheet |")

    parsed = JSON.parse(Xlsxrb::Audit::XsdSpecCoverage.format_json(report))
    assert_equal(summary[:types_count], parsed["summary"]["types_count"])
  end
end
