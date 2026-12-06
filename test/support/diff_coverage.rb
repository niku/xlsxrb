# frozen_string_literal: true

require "json"
require "open3"

module Xlsxrb
  module Quality
    # Evaluates line and branch coverage specifically on `lib/**/*.rb` lines touched by a git diff.
    module DiffCoverage
      DEFAULT_MIN_LINE = 90.0
      DEFAULT_MIN_BRANCH = 80.0

      module_function

      def check(base_ref:, coverage_file: "coverage/coverage.json", min_line: DEFAULT_MIN_LINE, min_branch: DEFAULT_MIN_BRANCH)
        raise "Missing coverage file: #{coverage_file}" unless File.exist?(coverage_file)

        coverage_data = JSON.parse(File.read(coverage_file, encoding: Encoding::UTF_8))
        changed_lines = changed_lines_for_base(base_ref)
        evaluate(changed_lines: changed_lines, coverage_data: coverage_data, min_line: min_line, min_branch: min_branch)
          .merge(base_ref: base_ref)
      end

      def changed_lines_for_base(base_ref)
        diff_text = +""
        if base_ref != "HEAD"
          stdout, _stderr, status = Open3.capture3("git", "diff", "-U0", "#{base_ref}...HEAD", "--", "lib/")
          diff_text = stdout if status.success?
        end

        if diff_text.empty?
          stdout, _stderr, status = Open3.capture3("git", "diff", "-U0", base_ref, "--", "lib/")
          diff_text = stdout if status.success?
        end

        parse_diff_lines(diff_text)
      end

      def parse_diff_lines(diff_text)
        result = Hash.new { |hash, key| hash[key] = [] }
        current_file = nil

        diff_text.each_line do |line|
          if line.start_with?("+++ b/")
            path = line.delete_prefix("+++ b/").strip
            current_file = path.start_with?("lib/") && path.end_with?(".rb") ? path : nil
          elsif line.start_with?("+++ /dev/null")
            current_file = nil
          elsif current_file && (match = line.match(/\A@@ -\d+(?:,\d+)? \+(\d+)(?:,(\d+))? @@/))
            start_line = match[1].to_i
            count = match[2] ? match[2].to_i : 1
            next if count.zero?

            result[current_file].concat((start_line...(start_line + count)).to_a)
          end
        end

        result.transform_values(&:uniq)
      end

      def evaluate(changed_lines:, coverage_data:, min_line: DEFAULT_MIN_LINE, min_branch: DEFAULT_MIN_BRANCH)
        file_map = normalize_coverage_map(coverage_data)
        file_reports = []
        total_lines = 0
        covered_lines = 0
        total_branches = 0
        covered_branches = 0

        changed_lines.keys.sort.each do |file_path|
          line_numbers = changed_lines[file_path]
          next if line_numbers.empty?

          entry = file_map[file_path] || {}
          line_hits = entry["lines"] || []
          branch_entries = entry["branches"] || []
          line_set = line_numbers.to_h { |n| [n, true] }

          file_lines_total = 0
          file_lines_covered = 0
          line_numbers.each do |ln|
            hit = line_hits[ln - 1]
            next unless hit.is_a?(Integer)

            file_lines_total += 1
            file_lines_covered += 1 if hit.positive?
          end

          file_branches_total = 0
          file_branches_covered = 0
          branch_entries.each do |branch|
            report_line = branch["report_line"]
            start_line = branch["start_line"]
            next unless line_set[report_line] || line_set[start_line]

            file_branches_total += 1
            file_branches_covered += 1 if branch["coverage"].to_i.positive?
          end

          total_lines += file_lines_total
          covered_lines += file_lines_covered
          total_branches += file_branches_total
          covered_branches += file_branches_covered

          next if file_lines_total.zero? && file_branches_total.zero?

          file_reports << {
            file: file_path,
            lines_covered: file_lines_covered,
            lines_total: file_lines_total,
            branches_covered: file_branches_covered,
            branches_total: file_branches_total
          }
        end

        line_percent = total_lines.zero? ? 100.0 : (covered_lines * 100.0 / total_lines).round(2)
        branch_percent = total_branches.zero? ? 100.0 : (covered_branches * 100.0 / total_branches).round(2)
        passed = line_percent >= min_line && branch_percent >= min_branch

        {
          files: file_reports,
          changed_lines_covered: covered_lines,
          changed_lines_total: total_lines,
          line_percent: line_percent,
          changed_branches_covered: covered_branches,
          changed_branches_total: total_branches,
          branch_percent: branch_percent,
          min_line: min_line,
          min_branch: min_branch,
          passed: passed
        }
      end

      def normalize_coverage_map(coverage_data)
        raw = coverage_data.is_a?(Hash) && coverage_data.key?("coverage") ? coverage_data["coverage"] : coverage_data
        return {} unless raw.is_a?(Hash)

        root_prefix = "#{Dir.pwd}/"
        raw.each_with_object({}) do |(path, data), acc|
          norm_path = path.to_s.delete_prefix(root_prefix)
          acc[norm_path] = data
        end
      end
    end
  end
end
