# frozen_string_literal: true

require "test_helper"
require "json"
require_relative "../support/structured_ooxml_fuzzer"

class FuzzRegressionsTest < Test::Unit::TestCase
  FIXTURES_DIR = File.expand_path("../fixtures/regressions", __dir__)

  def test_all_regression_fixtures_never_crash_or_hang
    fixtures = Dir.glob(File.join(FIXTURES_DIR, "*.xlsx"))
    refute_empty(fixtures, "Expected at least one regression fixture in #{FIXTURES_DIR}")

    fuzzer = Xlsxrb::Fuzz::StructuredOoxmlFuzzer.new(seeds: [], timeout_seconds: 5.0)

    fixtures.each do |xlsx_path|
      sidecar_path = xlsx_path.sub(/\.xlsx\z/, ".json")
      metadata = File.exist?(sidecar_path) ? JSON.parse(File.read(sidecar_path, encoding: Encoding::UTF_8)) : {}
      password = metadata["password"]

      bytes = File.binread(xlsx_path)
      result = fuzzer.evaluate(bytes, password: password, timeout_seconds: 5.0)
      assert(
        result.nil? || result[:allowed],
        "Regression fixture #{File.basename(xlsx_path)} triggered unexpected failure: #{result.inspect}"
      )
    end
  end
end
