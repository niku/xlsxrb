# frozen_string_literal: true

require "test_helper"
require_relative "support/renderer"
require_relative "support/comparator"
require "fileutils"
require "rbconfig"

class VisualTest < Test::Unit::TestCase
  BASELINES_DIR = File.expand_path("baselines", __dir__)
  OUTPUT_DIR = File.expand_path("output", __dir__)

  def assert_visual_match(name, fuzz: "5%", threshold: 100)
    example_path = File.expand_path("../../examples/visual/#{name}.rb", __dir__)
    raise "Example not found: #{example_path}" unless File.exist?(example_path)

    FileUtils.mkdir_p(OUTPUT_DIR)

    # 1. Generate XLSX
    xlsx_path = File.join(OUTPUT_DIR, "#{name}.xlsx")
    system("ruby", "-Ilib", example_path, xlsx_path)
    assert(File.exist?(xlsx_path), "Failed to generate XLSX for #{name}")

    # 2. Render to PNG
    candidate_dir = File.join(OUTPUT_DIR, name)
    FileUtils.rm_rf(candidate_dir)
    candidate_pngs = Xlsxrb::Visual::Renderer.render(xlsx_path, candidate_dir)

    # 3. Compare with baselines
    baseline_dir = File.join(BASELINES_DIR, name)
    assert(File.exist?(baseline_dir), "Baseline directory not found: #{baseline_dir}. Run `rake visual:baseline` first.")

    baseline_pngs = Dir.glob(File.join(baseline_dir, "page-*.png")).sort_by do |path|
      path.match(/page-(\d+)\.png/)[1].to_i
    end

    assert_equal(baseline_pngs.size, candidate_pngs.size, "Number of rendered pages mismatch for #{name}")

    baseline_pngs.each_with_index do |baseline_path, idx|
      candidate_path = candidate_pngs[idx]
      diff_path = File.join(candidate_dir, "diff-page-#{idx + 1}.png")

      diff_pixels = Xlsxrb::Visual::Comparator.compare(baseline_path, candidate_path, diff_path, fuzz: fuzz)

      assert(diff_pixels <= threshold, "Visual mismatch in #{name} page #{idx + 1}: #{diff_pixels} pixels differ (max allowed: #{threshold})")
    end
  end

  # Dynamically define visual match test cases for all examples
  Dir.glob(File.expand_path("../../examples/visual/*.rb", __dir__)).each do |example_path|
    name = File.basename(example_path, ".rb")
    test "#{name} visual match" do
      if name.start_with?("chart_") || name == "report_sales_dashboard"
        assert_visual_match(name, fuzz: "10%", threshold: 500)
      else
        assert_visual_match(name)
      end
    end
  end

  def assert_build_stream_visual_parity(name, fuzz: "5%", threshold: 100)
    example_path = File.expand_path("../../examples/visual/#{name}.rb", __dir__)
    raise "Example not found: #{example_path}" unless File.exist?(example_path)

    build_runner = <<~RUBY
      require "xlsxrb"
      example, out_path = ARGV.shift(2)
      Xlsxrb.singleton_class.prepend(Module.new do
        define_method(:write) do |target = Xlsxrb::OMITTED_TARGET, workbook = nil, **opts, &blk|
          return super(target, workbook, **opts, &blk) unless blk && workbook.nil?

          super(target, Xlsxrb.build(&blk), **opts.except(:shared_strings))
        end
      end)
      ARGV.replace([out_path])
      load example, true
    RUBY

    FileUtils.mkdir_p(OUTPUT_DIR)
    stream_xlsx = File.join(OUTPUT_DIR, "#{name}_parity_stream.xlsx")
    build_xlsx = File.join(OUTPUT_DIR, "#{name}_parity_build.xlsx")
    stream_dir = File.join(OUTPUT_DIR, "#{name}_parity_stream")
    build_dir = File.join(OUTPUT_DIR, "#{name}_parity_build")
    FileUtils.rm_rf(stream_dir)
    FileUtils.rm_rf(build_dir)

    assert(system(RbConfig.ruby, "-Ilib", example_path, stream_xlsx), "Failed stream generation for #{name}")
    assert(system(RbConfig.ruby, "-Ilib", "-e", build_runner, example_path, build_xlsx), "Failed build generation for #{name}")

    stream_pngs = Xlsxrb::Visual::Renderer.render(stream_xlsx, stream_dir)
    build_pngs = Xlsxrb::Visual::Renderer.render(build_xlsx, build_dir)

    assert_equal(stream_pngs.size, build_pngs.size, "Stream vs Build page count mismatch for #{name}")

    stream_pngs.each_with_index do |stream_png, idx|
      build_png = build_pngs[idx]
      diff_path = File.join(build_dir, "parity-diff-page-#{idx + 1}.png")
      diff_pixels = Xlsxrb::Visual::Comparator.compare(stream_png, build_png, diff_path, fuzz: fuzz)
      assert(diff_pixels <= threshold, "Stream vs Build visual mismatch in #{name} page #{idx + 1}: #{diff_pixels} pixels differ (max allowed: #{threshold})")
    end
  end

  %w[
    report_invoice
    report_multipage_ja
    styles_fonts_fills
    table_styles
  ].each do |name|
    test "#{name} stream vs build visual parity" do
      assert_build_stream_visual_parity(name)
    end
  end

  %w[
    report_sales_dashboard
    chart_bar
  ].each do |name|
    test "#{name} stream vs build visual parity" do
      assert_build_stream_visual_parity(name, fuzz: "10%", threshold: 500)
    end
  end
end
