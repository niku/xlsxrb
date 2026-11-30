# frozen_string_literal: true

require "test_helper"
require "fileutils"
require "json"
require "tmpdir"
require_relative "../support/structured_ooxml_fuzzer"

class StructuredOoxmlFuzzerTest < Test::Unit::TestCase
  def setup
    omit "Skip fuzzing tests under RBS runtime testing to prevent OOM / slowdown" if defined?(RBS::Test)
  end

  test "structured OOXML fuzzer completes deterministic smoke run without unhandled exceptions" do
    fuzzer = Xlsxrb::Fuzz::StructuredOoxmlFuzzer.new
    result = fuzzer.run(iterations: 40, seed: 20_261_130)

    assert_equal(40, result[:iterations])
    assert_equal(0, result[:failures].size, "Unexpected fuzzer failures: #{result[:failures].inspect}")
    assert_operator(result[:allowed_errors] + result[:passed], :==, 40)
  end

  test "shrinker reduces both operation lists and raw byte buffers to minimal failing cases" do
    fuzzer = Xlsxrb::Fuzz::StructuredOoxmlFuzzer.new(seeds: [{ name: "synthetic", bytes: "ABCD", password: nil }])
    seed_bytes = "SEED"
    ops = [
      { type: :corrupt_random_bytes, pos_frac: 0.0, payload_bytes: "31" },
      { type: :corrupt_random_bytes, pos_frac: 0.5, payload_bytes: "58" },
      { type: :corrupt_random_bytes, pos_frac: 0.75, payload_bytes: "32" }
    ]

    shrunk_ops = fuzzer.shrink(seed_bytes, "unused", operations: ops) do |candidate|
      candidate.include?("X".b)
    end
    assert_equal(1, shrunk_ops[:operations].size)
    assert_equal("58", shrunk_ops[:operations].first[:payload_bytes])
    assert_includes(shrunk_ops[:bytes], "X".b)

    raw_payload = "#{"A" * 20}BOOM#{"Z" * 20}".b
    shrunk_raw = fuzzer.shrink(seed_bytes, raw_payload, operations: nil) do |candidate|
      candidate.include?("BOOM".b)
    end
    assert_operator(shrunk_raw[:bytes].bytesize, :<, raw_payload.bytesize)
    assert_includes(shrunk_raw[:bytes], "BOOM".b)
  end

  test "run records and shrinks failures into artifact files when output_dir is specified" do
    fuzzer = Xlsxrb::Fuzz::StructuredOoxmlFuzzer.new(seeds: [{ name: "synthetic", bytes: "ABCD", password: nil }])
    fuzzer.define_singleton_method(:evaluate) do |_bytes, **_kwargs|
      { allowed: false, mode: :load, exception_class: "RuntimeError", message: "boom", backtrace: ["bt:1"] }
    end

    Dir.mktmpdir do |dir|
      result = fuzzer.run(iterations: 2, seed: 77, output_dir: dir)
      assert_equal(2, result[:failures].size)

      json_path = File.join(dir, "failure_77_0.json")
      xlsx_path = File.join(dir, "failure_77_0.xlsx")
      assert_path_exist(json_path)
      assert_path_exist(xlsx_path)

      parsed = JSON.parse(File.read(json_path))
      assert_equal("RuntimeError", parsed["exception_class"])
      assert_equal(77, parsed["seed"])
    end
  end
end
