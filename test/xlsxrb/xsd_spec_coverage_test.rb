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
    refute_includes(worksheet[:elements][:missing_both], "legacyDrawingHF")
    assert_includes(worksheet[:elements][:out_of_scope], "oleObjects")
    refute_includes(worksheet[:elements][:missing_both], "oleObjects")

    wb = by_type.fetch("CT_Workbook")
    assert_includes(wb[:elements][:out_of_scope], "smartTagPr")
    refute_includes(wb[:elements][:missing_both], "smartTagPr")

    wb_prot = by_type.fetch("CT_WorkbookProtection")
    refute_includes(wb_prot[:attributes][:missing_write], "workbookAlgorithmName")

    border = by_type.fetch("CT_Border")
    refute_includes(border[:elements][:missing_write], "start")
    refute_includes(border[:elements][:missing_write], "end")
    refute_includes(border[:elements][:missing_write], "diagonal")

    props = by_type.fetch("CT_Properties")
    assert_includes(props[:elements][:out_of_scope], "HiddenSlides")
    refute_includes(props[:elements][:missing_both], "HiddenSlides")
    %w[DocSecurity ScaleCrop LinksUpToDate SharedDoc HyperlinkBase HyperlinksChanged].each do |el|
      refute_includes(props[:elements][:missing_both], el)
    end

    targets = report[:recommended_targets]
    assert_empty(targets)

    comment = by_type.fetch("CT_Comment")
    refute_includes(comment[:elements][:missing_both], "commentPr")

    sheet_view = by_type.fetch("CT_SheetView")
    refute_includes(sheet_view[:elements][:missing_both], "pivotSelection")

    chart = by_type.fetch("CT_Chart")
    refute_includes(chart[:elements][:missing_both], "pivotFmts")

    row = by_type.fetch("CT_Row")
    refute_includes(row[:attributes][:missing_both], "spans")

    cell = by_type.fetch("CT_Cell")
    refute_includes(cell[:attributes][:missing_both], "cm")
    refute_includes(cell[:attributes][:missing_both], "vm")

    custom_prop = by_type.fetch("CT_Property")
    refute_includes(custom_prop[:attributes][:missing_both], "linkTarget")

    refute_includes(wb_prot[:attributes][:missing_both], "workbookPasswordCharacterSet")
    refute_includes(wb_prot[:attributes][:missing_both], "revisionsPasswordCharacterSet")

    markdown = Xlsxrb::Audit::XsdSpecCoverage.format_markdown(report)
    assert_includes(markdown, "# ECMA-376 XSD Specification Coverage")
    assert_includes(markdown, "| sml.xsd | CT_Worksheet |")
    assert_includes(markdown, "## Recommended Next Targets")
    refute_includes(markdown, "ADR 0015")

    parsed = JSON.parse(Xlsxrb::Audit::XsdSpecCoverage.format_json(report))
    assert_equal(summary[:types_count], parsed["summary"]["types_count"])
    assert_equal(targets.size, parsed["recommended_targets"].size)
  end
end
