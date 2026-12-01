# frozen_string_literal: true

if ENV["COVERAGE"] == "1" || ENV["CI"] == "true"
  require "simplecov"
  require "simplecov_json_formatter"

  SimpleCov.start do
    enable_coverage :branch
    skip "/test/"
    skip { |src| File.basename(src.filename).casecmp?("rakefile") }
    merging true
    merge_timeout 3600
    formatter SimpleCov::Formatter::JSONFormatter
    # Measured baseline across `rake test`: ~94.3% line, ~76.3% branch.
    minimum_coverage line: 93, branch: 75 if ENV["COVERAGE_GATE"] == "1"
  end
end
