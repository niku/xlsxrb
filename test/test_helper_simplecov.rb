# frozen_string_literal: true

if ENV["COVERAGE"] == "1" || ENV["CI"] == "true"
  require "simplecov"
  require "simplecov_json_formatter"

  # Under `--parallel=process` (see run_test_unit in the Rakefile) every worker
  # process records its own coverage. Each worker stores its result under its
  # own name so the merge keeps all of them, and only stores it on exit; the
  # main process, which exits after its workers, merges their results, writes
  # the report, and checks the minimum.
  test_unit_worker = ENV.key?("XLSXRB_TEST_MAIN_PID") && ENV["XLSXRB_TEST_MAIN_PID"] != Process.pid.to_s

  SimpleCov.start do
    if test_unit_worker
      command_name "test-unit worker #{Process.pid}"
      at_exit { SimpleCov.result }
    end
    enable_coverage :branch
    skip "/test/"
    skip { |src| File.basename(src.filename).casecmp?("rakefile") }
    merging true
    merge_timeout 3600
    formatter SimpleCov::Formatter::JSONFormatter
    # Measured baseline across `rake test`: ~94.3% line, ~76.3% branch.
    minimum_coverage line: 93, branch: 75 if ENV["COVERAGE_GATE"] == "1" && !test_unit_worker
  end
end
