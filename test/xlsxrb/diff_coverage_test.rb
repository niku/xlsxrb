# frozen_string_literal: true

require "test_helper"
require_relative "../support/diff_coverage"

class DiffCoverageTest < Test::Unit::TestCase
  def test_parse_diff_lines_extracts_ruby_lib_hunks_accurately
    diff = <<~DIFF
      diff --git a/lib/xlsxrb/example.rb b/lib/xlsxrb/example.rb
      index 1111111..2222222 100644
      --- a/lib/xlsxrb/example.rb
      +++ b/lib/xlsxrb/example.rb
      @@ -10,2 +10,0 @@ class Example
      @@ -20 +20 @@ class Example
      +  def foo
      @@ -30,3 +31,2 @@ class Example
      +  if bar
      +    baz
      diff --git a/test/xlsxrb/example_test.rb b/test/xlsxrb/example_test.rb
      index 1111111..2222222 100644
      --- a/test/xlsxrb/example_test.rb
      +++ b/test/xlsxrb/example_test.rb
      @@ -1 +1,2 @@
      +line1
      +line2
    DIFF

    parsed = Xlsxrb::Quality::DiffCoverage.parse_diff_lines(diff)
    assert_equal(["lib/xlsxrb/example.rb"], parsed.keys)
    assert_equal([20, 31, 32], parsed["lib/xlsxrb/example.rb"])
  end

  def test_evaluate_computes_line_and_branch_thresholds
    coverage_data = {
      "coverage" => {
        "lib/xlsxrb/example.rb" => {
          "lines" => [nil, 1, 0, 1, nil],
          "branches" => [
            { "start_line" => 2, "report_line" => 2, "coverage" => 3 },
            { "start_line" => 2, "report_line" => 2, "coverage" => 0 },
            { "start_line" => 4, "report_line" => 4, "coverage" => 2 }
          ]
        }
      }
    }

    passing = Xlsxrb::Quality::DiffCoverage.evaluate(
      changed_lines: { "lib/xlsxrb/example.rb" => [1, 2, 4, 5] },
      coverage_data: coverage_data,
      min_line: 90.0,
      min_branch: 60.0
    )
    assert_true(passing[:passed])
    assert_equal(2, passing[:changed_lines_covered])
    assert_equal(2, passing[:changed_lines_total])
    assert_in_delta(100.0, passing[:line_percent], 0.01)
    assert_equal(2, passing[:changed_branches_covered])
    assert_equal(3, passing[:changed_branches_total])
    assert_in_delta(66.67, passing[:branch_percent], 0.01)

    failing_branch = Xlsxrb::Quality::DiffCoverage.evaluate(
      changed_lines: { "lib/xlsxrb/example.rb" => [2, 4] },
      coverage_data: coverage_data,
      min_line: 90.0,
      min_branch: 80.0
    )
    assert_false(failing_branch[:passed])

    failing_line = Xlsxrb::Quality::DiffCoverage.evaluate(
      changed_lines: { "lib/xlsxrb/example.rb" => [2, 3, 4] },
      coverage_data: coverage_data,
      min_line: 90.0,
      min_branch: 50.0
    )
    assert_false(failing_line[:passed])
    assert_in_delta(66.67, failing_line[:line_percent], 0.01)

    empty_diff = Xlsxrb::Quality::DiffCoverage.evaluate(
      changed_lines: {},
      coverage_data: coverage_data,
      min_line: 90.0,
      min_branch: 80.0
    )
    assert_true(empty_diff[:passed])
    assert_in_delta(100.0, empty_diff[:line_percent], 0.01)
    assert_in_delta(100.0, empty_diff[:branch_percent], 0.01)
  end

  def test_evaluate_ignores_non_integer_simplecov_entries
    coverage_data = {
      "coverage" => {
        "lib/xlsxrb/example.rb" => {
          "lines" => [nil, 1, "ignored", "never", 0],
          "branches" => []
        }
      }
    }

    result = Xlsxrb::Quality::DiffCoverage.evaluate(
      changed_lines: { "lib/xlsxrb/example.rb" => [1, 2, 3, 4] },
      coverage_data: coverage_data,
      min_line: 90.0,
      min_branch: 80.0
    )
    assert_true(result[:passed])
    assert_equal(1, result[:changed_lines_covered])
    assert_equal(1, result[:changed_lines_total])
  end
end
