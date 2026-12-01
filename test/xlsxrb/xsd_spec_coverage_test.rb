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
    refute_empty(targets)
    tiers = targets.map { |t| t[:tier] }
    assert_equal(tiers.sort, tiers)
    refute_includes(tiers, 1)
    assert_includes(tiers, 2)

    target_pairs = targets.map { |t| [t[:complex_type], t[:name]] }
    refute_includes(target_pairs, %w[CT_Border start])
    refute_includes(target_pairs, %w[CT_Border end])
    refute_includes(target_pairs, %w[CT_PlotArea serAx])
    refute_includes(target_pairs, %w[CT_Table totalsRowShown])
    refute_includes(target_pairs, %w[CT_Properties DocSecurity])
    refute_includes(target_pairs, %w[CT_Worksheet legacyDrawingHF])
    refute_includes(target_pairs, %w[CT_Worksheet mergeCells])
    refute_includes(target_pairs, %w[CT_Worksheet extLst])
    refute_includes(target_pairs, %w[CT_Properties HiddenSlides])
    refute_includes(target_pairs, %w[CT_Worksheet oleObjects])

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
