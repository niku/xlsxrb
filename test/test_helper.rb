# frozen_string_literal: true

require_relative "test_helper_simplecov"

# Loading `rbs/test/setup` globally hooks every method call at runtime.
# This causes massive memory bloat (OOM) and extreme slowdowns during
# heavy property-based or benchmark testing. We only enable it
# selectively in CI via `bundle exec rake test:rbs`.
if ENV["RBS_TEST"] == "1"
  ENV["RBS_TEST_TARGET"] ||= "Xlsxrb::*"
  ENV["RBS_TEST_OPT"] ||= "-I sig -r bigdecimal -r date -r fileutils -r openssl -r pathname -r securerandom -r stringio -r tempfile -r time -r zlib"
  require "rbs/test/setup"

  # Worker processes send a test's exception to the main process with Marshal, which cannot dump
  # the RBS types that a type error refers to. The worker then died and the run never ended, so the
  # error keeps only its message.
  RBS::Test::Tester::TypeError.prepend(
    Module.new do
      def initialize(errors)
        super
        @errors = nil
      end
    end
  )
end

$LOAD_PATH.unshift File.expand_path("../lib", __dir__)
require "xlsxrb"

require "test-unit"
begin
  require "mutant/test_unit/coverage"
rescue LoadError
  # Mutant is not installed in all environments
end
begin
  require "pbt"
  Pbt.register_profile(:default, num_runs: 100, max_shrinks: 200, timeout: 180)
  Pbt.register_profile(:ci, num_runs: 100, max_shrinks: 200, timeout: 180)
  Pbt.register_profile(:quick, num_runs: 10, max_shrinks: 50, timeout: 180)
  Pbt.load_profile(:default)
  Pbt.configure_from_env
rescue LoadError
  # Pbt is not installed in all environments
end
require "open3"
require "fileutils"

class OpenXmlSdkScenarioRunner
  def self.sdk_runner_dll
    File.expand_path("../vendor/sdk_runner/bin/Release/net10.0/sdk_runner.dll", File.dirname(__FILE__))
  end

  def self.scenario_dir
    File.expand_path("fixtures/sdk_scenarios", __dir__)
  end

  def self.reader_fixture_dir
    File.expand_path("fixtures/reader_generated", __dir__)
  end

  def self.reader_fixture_scenario?(scenario_name)
    scenario_name.start_with?("reader_") && scenario_name.end_with?("_generated_by_sdk")
  end

  def self.reader_fixture_path(scenario_name)
    File.join(reader_fixture_dir, "#{scenario_name}.xlsx")
  end

  def self.scenario_path(scenario_name)
    File.join(scenario_dir, "#{scenario_name}.cs")
  end

  def self.ensure_reader_fixture!(scenario_name)
    return nil unless reader_fixture_scenario?(scenario_name)

    fixture_path = reader_fixture_path(scenario_name)
    return fixture_path if File.exist?(fixture_path)

    FileUtils.mkdir_p(reader_fixture_dir)
    FileUtils.touch(fixture_path)

    result = run_single_mode(scenario_path(scenario_name), fixture_path)
    raise "Failed to generate reader fixture for #{scenario_name}: #{result[:stderr]}" unless result[:success]

    fixture_path
  end

  def self.copy_reader_fixture(scenario_name, xlsx_path)
    fixture_path = ensure_reader_fixture!(scenario_name)
    return false unless fixture_path

    FileUtils.cp(fixture_path, xlsx_path)
    true
  rescue StandardError
    false
  end

  def self.run_single_scenario(scenario_path, xlsx_path)
    command = ["dotnet", sdk_runner_dll, scenario_path, xlsx_path]
    stdout, stderr, status = Open3.capture3(*command)
    {
      success: status.success?,
      stdout:,
      stderr:,
      command: command.join(" ")
    }
  end

  def self.run_single_mode(scenario_path, xlsx_path)
    run_single_scenario(scenario_path, xlsx_path)
  end
end

module XlsxrbThreadLocalWarningCapture
  def warn(message, *, **)
    if (buf = Thread.current[:xlsxrb_captured_warnings])
      buf << message
      return nil
    end
    super
  end
end
Warning.singleton_class.prepend(XlsxrbThreadLocalWarningCapture)

module Test
  module Unit
    class TestCase
      def capture_warnings
        old_verbose = $VERBOSE
        $VERBOSE = false if old_verbose.nil?
        buf = +""
        prev = Thread.current[:xlsxrb_captured_warnings]
        Thread.current[:xlsxrb_captured_warnings] = buf
        yield
        buf
      ensure
        Thread.current[:xlsxrb_captured_warnings] = prev
        $VERBOSE = old_verbose if old_verbose.nil?
      end

      # Runs the block without its warnings and returns what the block returns, for a test
      # that calls something deprecated on the way to what it checks.
      def without_warnings
        result = nil
        capture_warnings { result = yield }
        result
      end

      # Returns the attribute +name+ of a value object without the warning of its reader.
      def held(record, name)
        record.deconstruct_keys([name])[name]
      end

      # Returns the options Hash of a value object without the warning of its options reader.
      def options_of(record)
        record.deconstruct_keys([:options])[:options]
      end
    end
  end
end
