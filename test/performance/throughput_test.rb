# frozen_string_literal: true

require "test_helper"
require "json"
require "tempfile"

class ThroughputTest < Test::Unit::TestCase
  BASELINE_PATH = File.expand_path("baseline.json", __dir__)

  def setup
    omit "Skip performance throughput tests under RBS runtime testing to prevent slowdown" if defined?(RBS::Test)
  end

  def test_deterministic_allocation_bounds_streaming_write_and_read
    Tempfile.create(["throughput_alloc", ".xlsx"]) do |f|
      GC.start
      GC.disable
      alloc_before_write = GC.stat(:total_allocated_objects)

      Xlsxrb.write(f.path) do |wb|
        wb.sheet("Data") do |sheet|
          10_000.times do |i|
            sheet.row(["Row #{i}", i, "Status #{i}", 42.5])
          end
        end
      end

      alloc_after_write = GC.stat(:total_allocated_objects)
      GC.enable

      write_allocated = alloc_after_write - alloc_before_write
      write_per_row = write_allocated.to_f / 10_000

      # Invariant: Streaming write must allocate fewer than 25 objects per row (< 250,000 total for 10k rows)
      assert_operator write_allocated, :<, 250_000,
                      "Streaming write allocated #{write_allocated} objects (#{write_per_row.round(2)} per row), expected < 250,000"

      GC.start
      GC.disable
      alloc_before_read = GC.stat(:total_allocated_objects)
      row_count = 0

      Xlsxrb.read(f.path) do |sheet|
        sheet.each do |_row|
          row_count += 1
        end
      end

      alloc_after_read = GC.stat(:total_allocated_objects)
      GC.enable

      read_allocated = alloc_after_read - alloc_before_read
      read_per_row = read_allocated.to_f / 10_000

      assert_equal 10_000, row_count
      # Invariant: Streaming read must allocate fewer than 15 objects per row (< 150,000 total for 10k rows)
      assert_operator read_allocated, :<, 150_000,
                      "Streaming read allocated #{read_allocated} objects (#{read_per_row.round(2)} per row), expected < 150,000"

      assert_path_exist BASELINE_PATH, "Missing allocation baseline #{BASELINE_PATH}; run `bundle exec rake perf:baseline`"
      baseline = JSON.parse(File.read(BASELINE_PATH, encoding: Encoding::UTF_8))
      ratio = Float(baseline.fetch("max_regression_ratio"))
      write_limit = (baseline.fetch("write_alloc_total") * ratio).ceil
      read_limit = (baseline.fetch("read_alloc_total") * ratio).ceil

      assert_operator write_allocated, :<=, write_limit,
                      "Streaming write allocated #{write_allocated} objects, exceeding #{ratio}x baseline ceiling #{write_limit} (baseline=#{baseline["write_alloc_total"]}; refresh with `bundle exec rake perf:baseline` if intentional)"
      assert_operator read_allocated, :<=, read_limit,
                      "Streaming read allocated #{read_allocated} objects, exceeding #{ratio}x baseline ceiling #{read_limit} (baseline=#{baseline["read_alloc_total"]}; refresh with `bundle exec rake perf:baseline` if intentional)"
    end
  end

  # Builds and writes 40 charts of two series over a small table, and returns the file.
  def self.chart_workbook
    workbook = Xlsxrb.build do |w|
      w.sheet("S") do |sheet|
        10.times { |i| sheet.row([i, i * 2]) }
        40.times do |i|
          series = Array.new(2) { { name: "a", values: "S!$B$1:$B$10", categories: "S!$A$1:$A$10" } }
          sheet.chart(:line, title: "T#{i}", value_axis: { number_format: "0.0" }, series: series)
        end
      end
    end
    Xlsxrb.write(workbook)
  end

  def self.load_charts(bytes)
    Xlsxrb.load(StringIO.new(bytes)).sheet(0).charts.size
  end

  def test_deterministic_allocation_bounds_charts
    baseline = JSON.parse(File.read(BASELINE_PATH, encoding: Encoding::UTF_8))
    ratio = Float(baseline.fetch("max_regression_ratio"))
    bytes = nil
    count = nil
    { "chart_write_alloc_total" => -> { bytes = self.class.chart_workbook }, "chart_read_alloc_total" => -> { count = self.class.load_charts(bytes) } }.each do |name, work|
      2.times { work.call }
      GC.start
      before = GC.stat(:total_allocated_objects)
      work.call
      allocated = GC.stat(:total_allocated_objects) - before
      limit = (baseline.fetch(name) * ratio).ceil

      assert_operator allocated, :<=, limit, "#{name} is #{allocated}, exceeding #{ratio}x of the baseline #{baseline[name]} (refresh with `bundle exec rake perf:baseline` if intentional)"
    end
    assert_equal 40, count
  end

  def test_scaling_ratio_complexity_order_linear_growth
    measure_pipeline = lambda do |n|
      Tempfile.create(["scaling_ratio_#{n}", ".xlsx"]) do |f|
        GC.start
        alloc_before_write = GC.stat(:total_allocated_objects)
        t0_write = Process.clock_gettime(Process::CLOCK_MONOTONIC)

        Xlsxrb.write(f.path) do |wb|
          wb.sheet("Data") do |sheet|
            n.times do |i|
              sheet.row(["Row #{i}", i, "Status #{i}", 42.5])
            end
          end
        end

        t1_write = Process.clock_gettime(Process::CLOCK_MONOTONIC)
        alloc_after_write = GC.stat(:total_allocated_objects)

        alloc_before_read = GC.stat(:total_allocated_objects)
        t0_read = Process.clock_gettime(Process::CLOCK_MONOTONIC)
        read_count = 0

        Xlsxrb.read(f.path) do |sheet|
          sheet.each { |_r| read_count += 1 }
        end

        t1_read = Process.clock_gettime(Process::CLOCK_MONOTONIC)
        alloc_after_read = GC.stat(:total_allocated_objects)

        assert_equal n, read_count

        {
          write_time: [t1_write - t0_write, 0.0001].max,
          read_time: [t1_read - t0_read, 0.0001].max,
          write_alloc: alloc_after_write - alloc_before_write,
          read_alloc: alloc_after_read - alloc_before_read
        }
      end
    end

    small = measure_pipeline.call(2_000)
    large = measure_pipeline.call(20_000)

    # 10x input size increase (2,000 -> 20,000)
    # For O(N) complexity, the scaling ratio should remain close to 10x.
    # An O(N^2) regression would explode to ~100x.
    write_time_ratio = large[:write_time] / small[:write_time]
    read_time_ratio = large[:read_time] / small[:read_time]
    write_alloc_ratio = large[:write_alloc].to_f / small[:write_alloc]
    read_alloc_ratio = large[:read_alloc].to_f / small[:read_alloc]

    # Deterministic allocation ratio check: must stay <= 15.0x
    assert_operator write_alloc_ratio, :<=, 15.0,
                    "Write allocation ratio was #{write_alloc_ratio.round(2)}x, expected <= 15.0x for O(N) linear complexity"
    assert_operator read_alloc_ratio, :<=, 15.0,
                    "Read allocation ratio was #{read_alloc_ratio.round(2)}x, expected <= 15.0x for O(N) linear complexity"

    # Time ratio check with generous threshold to absorb CI load jitter (<= 25.0x)
    assert_operator write_time_ratio, :<=, 25.0,
                    "Write time ratio was #{write_time_ratio.round(2)}x, expected <= 25.0x"
    assert_operator read_time_ratio, :<=, 25.0,
                    "Read time ratio was #{read_time_ratio.round(2)}x, expected <= 25.0x"
  end

  def test_merge_overlap_check_scales_linearly
    measure = lambda do |count|
      a0 = GC.stat(:total_allocated_objects)
      t0 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      wb = Xlsxrb.build do |w|
        w.sheet("M") do |s|
          count.times { |i| s.merge("A#{i + 1}:B#{i + 1}") }
        end
      end
      t_build = [Process.clock_gettime(Process::CLOCK_MONOTONIC) - t0, 0.0005].max
      alloc_build = GC.stat(:total_allocated_objects) - a0

      a1 = GC.stat(:total_allocated_objects)
      t1 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      assert_equal true, wb.valid?
      t_valid = [Process.clock_gettime(Process::CLOCK_MONOTONIC) - t1, 0.0005].max
      alloc_valid = GC.stat(:total_allocated_objects) - a1

      io = StringIO.new
      a2 = GC.stat(:total_allocated_objects)
      t2 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      Xlsxrb.write(io) do |w|
        w.sheet("M") do |s|
          count.times { |i| s.merge("A#{i + 1}:B#{i + 1}") }
        end
      end
      t_stream = [Process.clock_gettime(Process::CLOCK_MONOTONIC) - t2, 0.0005].max
      alloc_stream = GC.stat(:total_allocated_objects) - a2

      {
        build: t_build, valid: t_valid, stream: t_stream,
        build_alloc: alloc_build, valid_alloc: alloc_valid, stream_alloc: alloc_stream
      }
    end

    measure.call(50)
    GC.start
    small = measure.call(400)
    GC.start
    large = measure.call(4_000)

    %i[build valid stream].each do |phase|
      alloc_ratio = large[:"#{phase}_alloc"].to_f / small[:"#{phase}_alloc"]
      assert_operator alloc_ratio, :<=, 15.0,
                      "#{phase} merge-overlap allocation ratio (400 -> 4,000) was #{alloc_ratio.round(2)}x, expected <= 15.0x"
      ratio = large[phase] / small[phase]
      assert_operator ratio, :<=, 25.0,
                      "#{phase} merge-overlap scaling ratio (400 -> 4,000) was #{ratio.round(2)}x, expected <= 25.0x"
      assert_operator large[phase], :<, 2.0,
                      "#{phase} with 4,000 merges took #{large[phase].round(3)}s, expected < 2.0s"
    end
  end

  def test_names_sheets_and_styles_scale_linearly
    settings = {
      "defined names" => ->(w, count) { w.sheet("S") { |s| count.times { |i| s.defined_name("name_#{i}_x", "A#{i + 1}") } } },
      "sheets" => ->(w, count) { count.times { |i| w.sheet("Sheet #{i}") } },
      "styles" => ->(w, count) { w.sheet("S") { |s| count.times { |i| s.row([1], cell_styles: [{ font_color: format("%06X", i), fill_color: format("%06X", i * 3) }]) } } }
    }
    calls = { "build" => ->(&block) { Xlsxrb.build(&block) }, "stream" => ->(&block) { Xlsxrb.write(StringIO.new, &block) } }
    settings.to_a.product(calls.to_a).each do |(name, setting), (form, call)|
      measure = lambda do |count|
        GC.start
        objects = GC.stat(:total_allocated_objects)
        time = Process.clock_gettime(Process::CLOCK_MONOTONIC)
        call.call { |w| setting.call(w, count) }
        [GC.stat(:total_allocated_objects) - objects, Process.clock_gettime(Process::CLOCK_MONOTONIC) - time]
      end
      measure.call(20)
      small, = measure.call(300)
      large, time = measure.call(3_000)
      assert_operator(large.to_f / small, :<=, 15.0, "objects of #{name} in a #{form} (300 -> 3,000)")
      assert_operator(time, :<, 3.0, "seconds of 3,000 #{name} in a #{form}")
    end
  end

  def test_large_and_mixed_merge_overlap_check_scales_linearly
    measure_blocks = lambda do |count|
      a0 = GC.stat(:total_allocated_objects)
      t0 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      wb = Xlsxrb.build do |w|
        w.sheet("M") do |s|
          count.times do |i|
            r1 = (i * 18) + 1
            s.merge("A#{r1}:R#{r1 + 17}")
          end
        end
      end
      t_build = [Process.clock_gettime(Process::CLOCK_MONOTONIC) - t0, 0.0005].max
      alloc_build = GC.stat(:total_allocated_objects) - a0

      a1 = GC.stat(:total_allocated_objects)
      t1 = Process.clock_gettime(Process::CLOCK_MONOTONIC)
      assert_equal true, wb.valid?
      t_valid = [Process.clock_gettime(Process::CLOCK_MONOTONIC) - t1, 0.0005].max
      alloc_valid = GC.stat(:total_allocated_objects) - a1

      { build: t_build, valid: t_valid, build_alloc: alloc_build, valid_alloc: alloc_valid }
    end

    measure_blocks.call(50)
    GC.start
    small = measure_blocks.call(400)
    GC.start
    large = measure_blocks.call(4_000)
    %i[build valid].each do |phase|
      alloc_ratio = large[:"#{phase}_alloc"].to_f / small[:"#{phase}_alloc"]
      assert_operator alloc_ratio, :<=, 15.0,
                      "#{phase} 18x18 merge-overlap allocation ratio (400 -> 4,000) was #{alloc_ratio.round(2)}x, expected <= 15.0x"
      ratio = large[phase] / small[phase]
      assert_operator ratio, :<=, 25.0,
                      "#{phase} 18x18 merge-overlap scaling ratio (400 -> 4,000) was #{ratio.round(2)}x, expected <= 25.0x"
      assert_operator large[phase], :<, 2.0,
                      "#{phase} with 4,000 18x18 merges took #{large[phase].round(3)}s, expected < 2.0s"
    end

    # Mixed layout: 4,000 small merges followed by 2,000 full-column merges.
    t_mixed = Process.clock_gettime(Process::CLOCK_MONOTONIC)
    wb_mixed = Xlsxrb.build do |w|
      w.sheet("M") do |s|
        4_000.times { |i| s.merge("A#{i + 1}:B#{i + 1}") }
        2_000.times do |i|
          col = Xlsxrb.column_letter(i + 2)
          s.merge("#{col}1:#{col}1048576")
        end
      end
    end
    elapsed_mixed = Process.clock_gettime(Process::CLOCK_MONOTONIC) - t_mixed
    assert_equal true, wb_mixed.valid?
    assert_operator elapsed_mixed, :<, 2.0,
                    "mixed 4,000 small + 2,000 full-column merges took #{elapsed_mixed.round(3)}s, expected < 2.0s"
  end
end
