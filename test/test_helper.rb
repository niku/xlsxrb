# frozen_string_literal: true

require_relative "test_helper_simplecov"

# Loading `rbs/test/setup` globally hooks every method call at runtime.
# This causes massive memory bloat (OOM) and extreme slowdowns during
# heavy property-based or benchmark testing. We only enable it
# selectively in CI via `bundle exec rake test:rbs`.
if ENV["RBS_TEST"] == "1"
  ENV["RBS_TEST_TARGET"] ||= "Xlsxrb::*"
  ENV["RBS_TEST_OPT"] ||= "-I sig -r bigdecimal -r date -r fileutils -r openssl -r pathname -r securerandom -r stringio -r tempfile -r time -r uri -r zlib"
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

      # Returns the warnings in +text+ other than the ones for a keyword that 0.4.0 rejects, for
      # a test of what such a keyword does with its value.
      def without_keyword_warnings(text)
        text.lines.grep_v(/\[Xlsxrb DEPRECATION\] keyword :\w+ for .* is deprecated; use /).join
      end

      # Returns the attribute +name+ of a value object without the warning of its reader.
      def held(record, name)
        record.deconstruct_keys([name])[name]
      end

      # Returns what a value object holds besides its attributes, or nil.
      def options_of(record)
        record.instance_variable_get(:@options)
      end

      # Asserts that the block, written on one line, gives one deprecation warning with +message+ that names that line.
      def assert_deprecated(message, &block)
        warnings = capture_warnings(&block)
        assert_equal("[Xlsxrb DEPRECATION] #{message}\n", warnings.sub(/\A.*?: warning: /, ""))
        # Under RBS runtime checks the caller of a method is their wrapper, so the place is compared without them.
        assert_equal(block.source_location.first(2).join(":"), warnings[/\A(.*?): warning: /, 1]) unless defined?(RBS::Test)
      end

      # Asserts that a value object takes, holds, and reads an attribute as +new+, and no longer as +old+, and
      # returns an instance that holds +value+. +reader+ names the reader of the attribute where it is not +new+,
      # as for a predicate, and +old_reader+ the one that is removed.
      def assert_removed_attribute(klass, new, old, value, other, reader: new, old_reader: old)
        record = klass.new(new => value)
        assert_equal(value, record.public_send(reader))
        assert_equal([true, false], [new, old].map { |name| record.to_h.key?(name) })
        assert_equal([record, record.hash], [klass.new(**record.to_h), klass.new(new => value).hash])
        assert_equal(other, record.with(new => other).public_send(reader))
        assert_equal({ new => value }, record.deconstruct_keys([new]))
        assert_equal({}, record.deconstruct_keys([old]))
        assert_equal(value, record.deconstruct_keys(nil)[new])
        assert_false(klass.method_defined?(old_reader), "#{klass}##{old_reader}")
        return record if defined?(RBS::Test)

        [[klass, :new], [record, :with]].each do |receiver, method|
          assert_raise(ArgumentError.new("unknown keyword: #{old.inspect} for #{klass}; use #{new.inspect}")) { receiver.public_send(method, old => value) }
        end
        record
      end

      # Asserts that a keyword of the DSL is taken as +new+, that it writes +xml+ into the entry +part+ in a built
      # workbook and in a stream, and that +old+ raises, with a message that names +new+. The block gives the
      # keywords it is called with to the workbook (+scope: :workbook+) or to a sheet of it.
      # +strict: false+ is for a value with which Excel does not open the file.
      def assert_removed_keyword(new, old, value, context:, part:, xml:, scope: :sheet, strict: true, &define)
        %i[build stream].each do |mode|
          write = lambda do |keywords|
            definition = lambda do |w|
              define.call(w, keywords) if scope == :workbook
              w.sheet("S") do |s|
                s.row([1])
                define.call(s, keywords) if scope == :sheet
              end
            end
            bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(strict_excel_mode: strict, &definition)) : Xlsxrb.write(strict_excel_mode: strict, &definition)
            Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry(part).force_encoding(Encoding::UTF_8) }
          end
          warnings = capture_warnings { assert_include(write.call({ new => value }), xml, "#{mode} #{new}") }
          assert_equal("", warnings, "#{mode} #{new}") unless defined?(RBS::Test)
          error = assert_raise(ArgumentError, "#{mode} #{old}") { write.call({ old => value }) }
          assert_equal("unknown keyword: #{old.inspect} for #{context}; use #{new.inspect}", error.message)
        end
      end

      # Asserts that a value object takes and reads the attribute it holds as +old+ under +new+ too, without a warning,
      # and returns an instance that holds +value+, for the test of the reader that warns. +reader+ names the
      # reader of the attribute where it is not +new+, as for a predicate.
      def assert_renamed_attribute(klass, new, old, value, other, reader: new)
        record = nil
        quiet = capture_warnings do
          record = klass.new(new => value)
          assert_equal([value, value], [record.public_send(reader), record.to_h[old]])
          assert_not_include(record.to_h, new)
          assert_equal([record, record.hash], [klass.new(**record.to_h), klass.new(old => value).hash])
          assert_equal([other, value], [record.with(new => other).public_send(reader), record.with(old => value).public_send(reader)])
          assert_equal({ new => value }, record.deconstruct_keys([new]))
          assert_equal(value, record.deconstruct_keys(nil)[old])
        end
        assert_equal("", quiet)
        [[klass, :new], [record, :with]].each do |receiver, method|
          error = assert_raise(ArgumentError) { receiver.public_send(method, new => value, old => value) }
          assert_equal("#{klass} takes #{new.inspect} or #{old.inspect}, not both", error.message)
        end
        record
      end

      # Asserts that a keyword of the DSL is taken under +new+ without a warning and under +old+ with one, and that
      # both write +xml+ into the entry +part+, in a built workbook and in a stream. The block is written on one
      # line and gives the keywords it is called with to the workbook (+scope: :workbook+) or to a sheet of it.
      # A keyword given under both names raises, unless +both: :reads+ says that the call still reads the two.
      # +strict: false+ is for a value with which Excel does not open the file.
      def assert_renamed_keyword(new, old, value, context:, part:, xml:, scope: :sheet, both: :raises, strict: true, &define)
        %i[build stream].each do |mode|
          write = lambda do |keywords|
            definition = lambda do |w|
              define.call(w, keywords) if scope == :workbook
              w.sheet("S") do |s|
                s.row([1])
                define.call(s, keywords) if scope == :sheet
              end
            end
            bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(strict_excel_mode: strict, &definition)) : Xlsxrb.write(strict_excel_mode: strict, &definition)
            Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.read_entry(part).force_encoding(Encoding::UTF_8) }
          end
          quiet = capture_warnings { assert_include(write.call({ new => value }), xml, "#{mode} #{new}") }
          warnings = capture_warnings { assert_include(write.call({ old => value }), xml, "#{mode} #{old}") }
          message = "[Xlsxrb DEPRECATION] keyword #{old.inspect} for #{context} is deprecated; use #{new.inspect}. It will be rejected in version 0.4.0.\n"
          if defined?(RBS::Test)
            # Under RBS runtime checks the caller the library asks about is their wrapper, so its own calls warn too.
            assert_not_include(quiet, "] keyword ", "#{mode} #{new}")
            assert_include(warnings, message, "#{mode} #{old}")
          else
            assert_equal("", quiet, "#{mode} #{new}")
            assert_equal("#{define.source_location.first(2).join(":")}: warning: #{message}", warnings, "#{mode} #{old}")
          end
          next assert_include(capture_warnings { assert_include(write.call({ new => value, old => value }), xml, "#{mode} both") }, message) if both == :reads

          error = assert_raise(ArgumentError, "#{mode} both") { capture_warnings { write.call({ new => value, old => value }) } }
          assert_equal("#{context} takes #{new.inspect} or #{old.inspect}, not both", error.message)
        end
      end
    end
  end
end
