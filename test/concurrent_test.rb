# frozen_string_literal: true

require "test_helper"

class ConcurrentTest < Test::Unit::TestCase
  def test_thread_safety
    threads = 5.times.map do |i|
      Thread.new do
        workbook = Xlsxrb.build do |w|
          w.sheet("Sheet#{i}") do |s|
            s.row(["Thread", i])
          end
        end
        [workbook.sheets.size, workbook.sheets[0].name]
      end
    end
    results = threads.map(&:value)
    results.each_with_index do |res, i|
      assert_equal [1, "Sheet#{i}"], res
    end
  end

  def test_ractor_checks_table_and_defined_names_as_excel_compares_them
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit_ractor_spawning_before_ruby4

    ractor = Ractor.new do
      Xlsxrb.build do |w|
        w.sheet("S") { |s| s.table("A1:B2", columns: %w[A B], name: "Sales\u30A2") }
        w.defined_name("Rate\uFF76\uFF9E\u30FC\u2460\u0662", "1")
        w.defined_name("rate\u30AC\u30A212", "2")
      end
    rescue StandardError => e
      [e.class.name, e.message]
    end
    assert_equal(["ArgumentError", "Duplicate defined name #{"rate\u30AC\u30A212".inspect}"], ractor.value)
  end

  def test_ractor_safety
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit_ractor_spawning_before_ruby4

    ractors = 5.times.map do |i|
      Ractor.new(i) do |idx|
        workbook = Xlsxrb.build do |w|
          w.sheet("Sheet#{idx}") do |s|
            s.row(["Ractor", idx])
          end
        end
        [workbook.sheets.size, workbook.sheets[0].name]
      rescue StandardError => e
        [e.class.name, e.message]
      end
    end

    results = ractors.map(&:value)
    results.each_with_index do |res, i|
      assert_equal [1, "Sheet#{i}"], res
    end
  end

  def test_element_constructor_ractor_safety
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit_ractor_spawning_before_ruby4

    ractors = 4.times.map do |idx|
      Ractor.new(idx) do |i|
        col = Xlsxrb::Elements::Column.new(index: 1, width: 12.5)
        row = Xlsxrb::Elements::Row.new(index: i + 1, height: 20.0)
        img = Xlsxrb::Elements::Image.new(filename: "test.png")
        meta = Xlsxrb::Elements::CoreProperties.new(creator: "Test #{i}")
        [col.width, row.index, img.filename, meta.creator]
      end
    end

    results = ractors.map(&:value)
    results.each_with_index do |res, idx|
      assert_equal [12.5, idx + 1, "test.png", "Test #{idx}"], res
    end
  end

  def test_all_xlsxrb_constants_are_ractor_shareable
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)

    visited = Set.new
    unshareable = []
    # Module#constants leaves out private constants, and const_get reads them.
    names = Dir[File.expand_path("../lib/**/*.rb", __dir__)].flat_map { |file| File.read(file, encoding: Encoding::UTF_8).scan(/^\s*([A-Z]\w*)\s*=[^=~]/).flatten }.uniq

    scan_constants = lambda do |mod|
      return if visited.include?(mod)

      visited.add(mod)
      (mod.constants(false) | names.map(&:to_sym).select { |name| mod.const_defined?(name, false) }).each do |c|
        val = mod.const_get(c)
        unshareable << "#{mod}::#{c} (#{val.class})" unless Ractor.shareable?(val)

        scan_constants.call(val) if val.is_a?(Module) && val.name&.start_with?("Xlsxrb")
      end
    end

    scan_constants.call(Xlsxrb)
    assert_empty unshareable, "Found non-shareable constants in Xlsxrb namespace: #{unshareable.join(", ")}"
  end

  def test_drawings_formulas_and_pivot_tables_are_written_and_read_in_a_ractor
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit_ractor_spawning_before_ruby4

    result = Ractor.new do
      block = proc do |w|
        w.sheet("S") do |s|
          s.header_footer(odd_header: "a", first_header: "b", different_first: true)
          s.row(%w[Name Amount])
          s.row(["x", 1])
          s.row(["y", Xlsxrb.formula("XLOOKUP(1,B1:B2,B1:B2)", cached_value: 1)])
          s.chart(type: :bar, series: [{ categories: "A2:A3", values: "B2:B3" }], legend: { position: :right, line: { color: "FF0000" } })
          s.pivot_table("A1:B3", destination: "F1", row_fields: ["Name"], data_fields: ["Amount"])
          s.sparkline_group(sparklines: [{ sqref: "C2", formula: "S!B2:B3" }])
          s.shape(preset: :rect, text: "t", fill: { color: "FF0000" }, line: { color: "00FF00" }, font: { bold: true }, effects: { glow: { radius: 5, color: "FF0000" } })
        end
      end
      [Xlsxrb.write(&block), Xlsxrb.write(Xlsxrb.build(&block))].map do |bytes|
        sheet = Xlsxrb.load(StringIO.new(bytes))[0]
        [sheet.charts.size, sheet.pivot_tables.size, sheet.sparkline_groups.size, sheet.shapes.size, sheet["B3"].formula_expression]
      end
    end.value
    assert_equal([[1, 1, 1, 1, "XLOOKUP(1,B1:B2,B1:B2)"]] * 2, result)
  end

  def test_full_pipeline_ractor_parallelism
    omit "Ractors are not supported in this Ruby version" unless defined?(Ractor)
    omit "RBS::Test runtime hooks are incompatible with Ractor isolation" if defined?(RBS::Test)
    omit_ractor_spawning_before_ruby4

    worker_count = 4
    ractors = worker_count.times.map do |idx|
      Ractor.new(idx) do |i|
        # 1. Write workbook with multiple data types and styles
        xlsx_bin = Xlsxrb.write do |wb|
          wb.sheet("Data") do |s|
            s.row(["Worker", i, 123.45, Date.new(2026, 10, 23), Xlsxrb.formula("B1*2", cached_value: i * 2)])
            s.style("A1", bold: true, font_color: "0000FF")
          end
          wb.sheet("Info") do |s|
            s.row(["Metadata", "Ractor-#{i}"])
          end
        end

        # 2. In-Memory read
        mem_wb = Xlsxrb.load(StringIO.new(xlsx_bin))
        mem_sheet = mem_wb.sheets[0]
        mem_worker_id = mem_sheet.rows[0].cells[1].value

        # 3. Streaming read
        stream_meta = nil
        Xlsxrb.read(StringIO.new(xlsx_bin)) do |sheet|
          next unless sheet.name == "Info"

          sheet.each do |row|
            stream_meta = row.values[1]
          end
        end

        # 4. Streaming transform
        mod_io = StringIO.new
        Xlsxrb.write(mod_io) do |w|
          Xlsxrb.read(StringIO.new(xlsx_bin)) do |sheet|
            w.sheet(sheet.name) do |ws|
              sheet.each_row do |row|
                vals = row.values.dup
                vals[1] = "Success-#{i}" if sheet.name == "Info" && vals[0] == "Metadata"
                ws.row(vals)
              end
            end
          end
        end

        mod_wb = Xlsxrb.load(StringIO.new(mod_io.string))
        mod_val = mod_wb.sheets[1].rows[0].cells[1].value

        {
          success: true,
          mem_worker_id: mem_worker_id,
          stream_meta: stream_meta,
          mod_val: mod_val
        }
      rescue StandardError => e
        {
          success: false,
          error_class: e.class.name,
          error_message: e.message
        }
      end
    end

    results = ractors.map(&:value)
    results.each_with_index do |res, idx|
      assert_true res[:success], "Ractor #{idx} failed: #{res[:error_class]}: #{res[:error_message]}"
      assert_equal idx, res[:mem_worker_id]
      assert_equal "Ractor-#{idx}", res[:stream_meta]
      assert_equal "Success-#{idx}", res[:mod_val]
    end
  end

  private

  # Ruby 3.4's experimental Ractor implementation can deadlock when Ractors run alongside
  # the parallel test threads (the process hangs in ractor_take at exit), so Ractor
  # isolation is tested on Ruby 4.0 and later only.
  def omit_ractor_spawning_before_ruby4
    omit "Spawning Ractors is tested on Ruby 4.0 and later" if Gem::Version.new(RUBY_VERSION) < Gem::Version.new("4.0")
  end
end
