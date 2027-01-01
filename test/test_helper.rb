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
      # Returns a loaded workbook that is written from the attributes of its images, shapes, charts, and pivot
      # tables, for a test of what the attributes hold. Those that are not changed are written as they were read otherwise.
      def without_kept_parts(workbook)
        Xlsxrb::Ooxml::KeptParts.keep(workbook, nil)
      end

      # Returns the file +bytes+ with the part +name+ replaced by the result of the block, or without it for nil.
      def rewrite_entry(bytes, name)
        parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
        Tempfile.create(["rewritten", ".xlsx"]) do |file|
          generator = Xlsxrb::Ooxml::ZipGenerator.new(file.path)
          parts.each do |entry, content|
            content = yield(content) if entry == name
            generator.add_entry(entry, content) if content
          end
          generator.generate
          File.binread(file.path)
        end
      end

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

      # Asserts that the block, written on one line, gives one deprecation warning with +message+ that names that line.
      # Returns what the block returns.
      def assert_deprecated(message, &block)
        result = nil
        warnings = capture_warnings { result = block.call }
        assert_equal("[Xlsxrb DEPRECATION] #{message}\n", warnings.sub(/\A.*?: warning: /, ""))
        # Under RBS runtime checks the caller of a method is their wrapper, so the place is compared without them.
        assert_equal(block.source_location.first(2).join(":"), warnings[/\A(.*?): warning: /, 1]) unless defined?(RBS::Test)
        result
      end

      # Calls new and with as the library does. The code is given a path inside the library, by which the library knows its own calls.
      LIBRARY_CALL = Module.new.tap do |library|
        library.module_eval(<<~RUBY, File.expand_path("../lib/xlsxrb/evaluated.rb", __dir__), 1) # rubocop:disable Style/EvalWithLocation
          def self.new_object(klass, attributes) = klass.new(**attributes)
          def self.changed_object(object, changes) = object.with(**changes)
        RUBY
      end
      private_constant :LIBRARY_CALL

      # Returns an object as the reader makes one of what a file holds, without the checks of what a caller gives.
      def loaded_object(klass, **attributes)
        return klass.holding(attributes) if klass.include?(Xlsxrb::Elements::ChartRecord)
        return klass.from_spec(attributes.fetch(:column_id, 0), attributes) if klass == Xlsxrb::Elements::FilterColumn

        LIBRARY_CALL.new_object(klass, attributes)
      end

      # Returns a copy of +object+ that holds +changes+ as if a file had them, without the checks of what a caller gives.
      def loaded_with(object, **changes)
        return object.class.holding({ **object.deconstruct_keys(nil), **changes }) if object.is_a?(Xlsxrb::Elements::ChartRecord)

        LIBRARY_CALL.changed_object(object, changes)
      end

      # Returns what a value object holds besides its attributes, or nil.
      def options_of(record)
        record.instance_variable_get(:@options)
      end

      # Returns the message of the ArgumentError that the block raises, or nil when it raises none.
      def rejection
        yield
        nil
      rescue ArgumentError => e
        e.message
      end

      # Asserts that the block, called with the sheet "S" and the workbook, raises ArgumentError with +message+ in
      # Xlsxrb.build and in a stream, and that the file is then the one that is written without the call.
      # +before+ is called with the same arguments first, for what the call needs. The block calls one method.
      def assert_rejected(message, before: nil, strict: true, &call)
        %i[build stream].each do |mode|
          files = [true, false].map do |with_call|
            definition = lambda do |w|
              w.sheet("S") do |s|
                before&.call(s, w)
                if with_call
                  error = assert_raise(ArgumentError, "#{mode}: #{message}") { call.call(s, w) }
                  assert_equal(message, error.message, mode)
                end
                s.row(["end"])
              end
            end
            bytes = mode == :build ? Xlsxrb.write(Xlsxrb.build(strict_excel_mode: strict, &definition)) : Xlsxrb.write(strict_excel_mode: strict, &definition)
            # The library makes up a GUID for a thread and its author, so each is compared by its place, and gives
            # the thread the time of the call.
            guids = Hash.new { |held, guid| held[guid] = "guid#{held.size}" }
            Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |zip| zip.entry_names.sort.to_h { |name| [name, zip.read_entry(name).b.gsub(/\{\h{8}(?:-\h{4}){3}-\h{12}\}/n, &guids).gsub(/ dT="[^"]*"/n, "")] } }
          end
          assert_equal(files[1], files[0], "#{mode}: what the rejected call left (#{message})")
        end
      end

      # Asserts as {assert_rejected} does that the block raises because Excel does not open a file with what it
      # gives, and that without strict_excel_mode it is written, the errors of the workbook tell of it, and the
      # file is read and written again. +told+ is what the errors say of it, and +loaded+ the ones of the workbook
      # that is read, which is nil where the file does not hold it.
      def assert_refused_by_excel(problem, before: nil, told: problem, loaded: told, &call)
        assert_rejected("#{problem}. Excel does not open a file with it", before: before, &call)
        definition = ->(w) { w.sheet("S") { |s| before&.call(s, w) || call.call(s, w) } }
        built = nil
        bytes = nil
        assert_nothing_raised(ArgumentError, problem) do
          built = Xlsxrb.build(strict_excel_mode: false, &definition)
          bytes = Xlsxrb.write(strict_excel_mode: false, &definition)
        end
        assert_include(built.errors.map(&:message), told)
        workbook = Xlsxrb.load(StringIO.new(bytes))
        loaded ? assert_include(workbook.errors.map(&:message), loaded) : assert_empty(workbook.errors)
        assert_nothing_raised(problem) { Xlsxrb.write(workbook) }
      end

      # Asserts that a value object takes, holds, and reads an attribute as +new+, and no longer as +old+, and
      # returns an instance that holds +value+. +reader+ names the reader of the attribute where it is not +new+,
      # as for a predicate, and +old_reader+ the one that is removed. +plain+ is what to_h and a pattern give for
      # +value+ where that is not +value+ itself.
      def assert_removed_attribute(klass, new, old, value, other, reader: new, old_reader: old, plain: value)
        record = klass.new(new => value)
        assert_equal(value, record.public_send(reader))
        assert_equal([true, false], [new, old].map { |name| record.to_h.key?(name) })
        assert_equal([record, record.hash], [klass.new(**record.to_h), klass.new(new => value).hash])
        assert_equal(other, record.with(new => other).public_send(reader))
        assert_equal({ new => plain }, record.deconstruct_keys([new]))
        assert_equal({}, record.deconstruct_keys([old]))
        assert_equal(plain, record.deconstruct_keys(nil)[new])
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
    end
  end
end
