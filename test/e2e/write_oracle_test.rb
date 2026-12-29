# frozen_string_literal: true

require "test_helper"
require "date"
require "tmpdir"
require_relative "../support/combinatorial_matrix"
require_relative "../support/kitchen_sink_workbook"

# Validates compound and multi-feature workbooks against the Microsoft Open XML SDK
# schema/package validator.
class WriteOracleTest < Test::Unit::TestCase
  SCENARIO_DIR = File.expand_path("../fixtures/sdk_scenarios", __dir__)
  VISUAL_EXAMPLES_DIR = File.expand_path("../../examples/visual", __dir__)

  def sdk_available?
    system("which dotnet > /dev/null 2>&1")
  end

  def assert_sdk_scenario(scenario_name, xlsx_path)
    scenario_path = File.join(SCENARIO_DIR, "#{scenario_name}.cs")
    result = OpenXmlSdkScenarioRunner.run_single_scenario(scenario_path, xlsx_path)
    assert(result[:success], "Open XML SDK #{scenario_name} failed for #{xlsx_path}:\n#{result[:stderr]}\n#{result[:stdout]}")
    assert_includes result[:stdout], "SCENARIO_PASS"
  end

  test "kitchen-sink stream, build, and resaved outputs pass Open XML SDK validation" do
    omit "dotnet is not available" unless sdk_available?

    Dir.mktmpdir do |dir|
      %i[stream build].each do |mode|
        path = File.join(dir, "kitchen_sink_#{mode}.xlsx")
        bytes = KitchenSinkWorkbook.build_bytes(mode: mode)
        File.binwrite(path, bytes)
        assert_sdk_scenario("validate_openxml_package", path)

        resaved_path = File.join(dir, "kitchen_sink_#{mode}_resaved.xlsx")
        wb = Xlsxrb.load(StringIO.new(bytes))
        Xlsxrb.write(resaved_path, wb)
        assert_sdk_scenario("validate_openxml_package", resaved_path)
      end
    end
  end

  test "kitchen-sink Agile encrypted output passes Open XML SDK decryption and validation" do
    omit "dotnet is not available" unless sdk_available?

    Dir.mktmpdir do |dir|
      path = File.join(dir, "kitchen_sink_encrypted.xlsx")
      # Must use the fixed password expected by encryption_standard_validation.cs.
      bytes = KitchenSinkWorkbook.build_bytes(mode: :stream, password: "OpenXmlSecretPass123", large_rows: 50)
      File.binwrite(path, bytes)
      assert_sdk_scenario("encryption_standard_validation", path)
    end
  end

  test "combinatorial 1904/shared/array formula/rich-text/chart/table book passes Open XML SDK in both modes" do
    omit "dotnet is not available" unless sdk_available?

    author_proc = lambda do |wb|
      wb.workbook_properties(date1904: true)
      wb.style(:hdr, bold: true, fill_color: "FF1F4E78", font_color: "FFFFFFFF")
      wb.style(:dt, number_format: "yyyy-mm-dd")

      wb.sheet("Main 1904") do |s|
        s.merge("A1:D1")
        rt = Xlsxrb.rich_text({ text: "Q1 ", font: { bold: true } }, { text: "Metrics", font: { italic: true } })
        s.row([rt, nil, nil, nil], cell_styles: :hdr)
        s.row(%w[Date Qty Price Total], cell_styles: :hdr)
        s.row([Date.new(2024, 1, 15), 2, 100, Xlsxrb.shared_formula("B3*C3", ref: "D3:D5", shared_index: 0, cached_value: 200)],
              cell_styles: [:dt, nil, nil, nil])
        s.row([Date.new(2024, 2, 15), 3, 150, Xlsxrb.shared_formula(shared_index: 0, cached_value: 450)],
              cell_styles: [:dt, nil, nil, nil])
        s.row([Date.new(2024, 3, 15), 4, 200, Xlsxrb.shared_formula(shared_index: 0, cached_value: 800)],
              cell_styles: [:dt, nil, nil, nil])
        s.row(["Array", nil, nil, Xlsxrb.array_formula("SUM(B3:B5*C3:C5)", ref: "D6", cached_value: 1450)])

        s.table("A2:D5", columns: %w[Date Qty Price Total], name: "Orders1904", style_info: "TableStyleMedium4")
        s.conditional_format("D3:D5", type: :cell_is, operator: :greater_than, formulas: "300", priority: 1, fill_color: "FFE2EFDA")
        s.data_validation("B3:B5", type: :whole, operator: :greater_than, formula1: "0")
        s.comment("A3", "First 1904 order", author: "Oracle")
        s.hyperlink("A6", "https://example.com/1904", tooltip: "1904 reference")
        s.print_titles(rows: "1:2")
        s.chart(type: :column, title: "Order Totals", from_column: 5, from_row: 1, to_column: 10, to_row: 12,
                series: [{ name: "Total", categories: "'Main 1904'!$A$3:$A$5", values: "'Main 1904'!$D$3:$D$5" }])
      end
    end

    Dir.mktmpdir do |dir|
      stream_path = File.join(dir, "combo_stream.xlsx")
      Xlsxrb.write(stream_path, &author_proc)
      assert_sdk_scenario("validate_openxml_package", stream_path)

      build_path = File.join(dir, "combo_build.xlsx")
      Xlsxrb.write(build_path, Xlsxrb.build(&author_proc))
      assert_sdk_scenario("validate_openxml_package", build_path)
    end
  end

  test "compound visual report examples pass Open XML SDK in both stream and build modes" do
    omit "dotnet is not available" unless sdk_available?

    reports = Dir.glob(File.join(VISUAL_EXAMPLES_DIR, "report_*.rb"))
    omit "No compound report examples present yet" if reports.empty?

    build_runner = <<~RUBY
      require "xlsxrb"
      example_path, out_path = ARGV.shift(2)
      Xlsxrb.singleton_class.prepend(Module.new do
        define_method(:write) do |target = Xlsxrb::OMITTED_TARGET, workbook = nil, **opts, &blk|
          return super(target, workbook, **opts, &blk) unless blk && workbook.nil?

          super(target, Xlsxrb.build(&blk), **opts.except(:shared_strings))
        end
      end)
      ARGV.replace([out_path])
      load example_path, true
    RUBY

    Dir.mktmpdir do |dir|
      reports.each do |report_path|
        base = File.basename(report_path, ".rb")
        stream_xlsx = File.join(dir, "#{base}_stream.xlsx")
        build_xlsx = File.join(dir, "#{base}_build.xlsx")

        assert system(RbConfig.ruby, "-Ilib", report_path, stream_xlsx), "Failed stream report #{base}"
        assert_sdk_scenario("validate_openxml_package", stream_xlsx)

        assert system(RbConfig.ruby, "-Ilib", "-e", build_runner, report_path, build_xlsx), "Failed build report #{base}"
        assert_sdk_scenario("validate_openxml_package", build_xlsx)
      end
    end
  end

  test "pairwise covering array outputs pass Open XML SDK validation" do
    omit "dotnet is not available" unless sdk_available?

    Dir.mktmpdir do |dir|
      Xlsxrb::TestSupport::CombinatorialMatrix.covering_array.each_with_index do |features, idx|
        next if features.include?(:encryption)

        out = Xlsxrb::TestSupport::CombinatorialMatrix.build_workbook_bytes(features, mode: :stream)
        path = File.join(dir, "pairwise_#{idx}.xlsx")
        File.binwrite(path, out[:bytes])
        assert_sdk_scenario("validate_openxml_package", path)
      end
    end
  end
end
