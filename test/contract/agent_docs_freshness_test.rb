# frozen_string_literal: true

require "test_helper"
require "rake"

class AgentDocsFreshnessTest < Test::Unit::TestCase
  ROOT = File.expand_path("../..", __dir__)
  RAKEFILE_PATH = File.join(ROOT, "Rakefile")
  DOC_FILES = (
    [File.join(ROOT, "AGENTS.md"), File.join(ROOT, "docs/QA_AGENTS.md")] +
    Dir.glob(File.join(ROOT, ".agents/skills/*/SKILL.md"))
  ).freeze

  IGNORED_OUTPUT_PREFIXES = %w[
    coverage/
    doc/
    tmp/
    test/visual/output/
    test/visual/baselines/
  ].freeze

  def test_referenced_rake_tasks_exist
    defined_tasks = load_rake_task_names
    refute_empty(defined_tasks)

    missing = []
    DOC_FILES.each do |path|
      rel_doc = path.delete_prefix("#{ROOT}/")
      content = File.read(path, encoding: Encoding::UTF_8)
      content.scan(/(?:bundle\s+exec\s+rake|`)rake\s+([a-z][a-z0-9_]*(?::[a-z][a-z0-9_]*)*)/) do |task_name,|
        missing << "#{rel_doc}: rake #{task_name}" unless defined_tasks.include?(task_name)
      end
      content.scan(/\bbundle\s+exec\s+rake\s+([a-z][a-z0-9_]*(?::[a-z][a-z0-9_]*)*)/) do |task_name,|
        missing << "#{rel_doc}: rake #{task_name}" unless defined_tasks.include?(task_name)
      end
    end

    assert_empty(missing.uniq, "Stale rake task reference(s) in AI agent docs: #{missing.uniq.inspect}")
  end

  def test_referenced_repository_paths_exist
    missing = []
    DOC_FILES.each do |path|
      rel_doc = path.delete_prefix("#{ROOT}/")
      content = File.read(path, encoding: Encoding::UTF_8)
      content.scan(%r{\b((?:lib|test|bin|docs|\.agents|\.github)/[A-Za-z0-9_./*-]+)}) do |raw_ref,|
        next if raw_ref.end_with?("...")

        cleaned = raw_ref.sub(/[.,:;)`'"]+\z/, "")
        next if cleaned.include?("*") || cleaned.include?("<")
        next if IGNORED_OUTPUT_PREFIXES.any? { |prefix| cleaned.start_with?(prefix) }
        next if %w[lib/ test/ sig/].include?(cleaned)

        target = File.join(ROOT, cleaned)
        missing << "#{rel_doc}: #{cleaned}" unless File.exist?(target) || Dir.exist?(target)
      end
    end

    assert_empty(missing.uniq, "Missing repository path(s) referenced in AI agent docs: #{missing.uniq.inspect}")
  end

  def test_documented_mutant_pure_subject_count_matches_rakefile
    live_count = extract_mutant_pure_subject_count
    assert_operator(live_count, :>, 0)

    mismatches = []
    DOC_FILES.each do |path|
      rel_doc = path.delete_prefix("#{ROOT}/")
      content = File.read(path, encoding: Encoding::UTF_8)
      content.scan(/\b(\d+)\s+(?:pure(?:\s+functional)?\s+)?subjects\b/) do |num_str,|
        documented = num_str.to_i
        mismatches << "#{rel_doc}: documented #{documented}, actual #{live_count}" unless documented == live_count
      end
    end

    assert_empty(mismatches, "Outdated mutant:pure subject count in AI agent docs: #{mismatches.inspect}")
  end

  private

  def load_rake_task_names
    original_app = Rake.application
    app = Rake::Application.new
    Rake.application = app
    app.load_rakefile
    app.tasks.map(&:name)
  ensure
    Rake.application = original_app
  end

  def extract_mutant_pure_subject_count
    rake_src = File.read(RAKEFILE_PATH, encoding: Encoding::UTF_8)
    pure_section = rake_src[/namespace :mutant do.*?task :pure do(.*?)default_subjects = subject_groups/m, 1]
    raise "Could not locate mutant:pure subject_groups in Rakefile" unless pure_section

    pure_section.scan(/"(Xlsxrb::[^"]+)"/).flatten.uniq.size
  end
end
