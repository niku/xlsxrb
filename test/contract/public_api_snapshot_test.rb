# frozen_string_literal: true

require "test_helper"
require "json"
require_relative "../support/public_api_snapshot"

class PublicApiSnapshotTest < Test::Unit::TestCase
  SNAPSHOT_PATH = File.expand_path("../fixtures/public_api_snapshot.json", __dir__)
  SIG_DIR = File.expand_path("../../sig/generated", __dir__)

  # What a class of the library promises beyond its signatures.
  class SampleRecord
    LIMIT = 10
    NAMES = %i[first second].freeze
    BOUNDS = { row: (0..7), "text" => [1.5, nil] }.freeze
    INTERNAL = 1
    HIDDEN = 2
    private_constant :HIDDEN

    # A class is a container, not a constant with a value.
    Nested = Class.new

    def initialize(ref, name:, size: 1, **others)
      @values = [ref, name, size, others]
    end

    def to_h
      { values: @values }
    end
  end

  class SampleError < ArgumentError
    include Comparable
  end

  def test_public_api_matches_committed_snapshot
    omit "The constructors that RBS runtime checks wrap do not name their keywords" if defined?(RBS::Test)
    assert_path_exist(SNAPSHOT_PATH, "Missing public API snapshot fixture; run `bundle exec rake api:snapshot`")

    expected = JSON.parse(File.read(SNAPSHOT_PATH, encoding: Encoding::UTF_8))
    actual = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: SIG_DIR)
    delta = Xlsxrb::Quality::PublicApiSnapshot.diff(expected, actual)

    messages = []
    messages << "Removed @api public symbols (use Xlsxrb::Deprecation first unless removing deprecated APIs):\n  - #{delta[:removed].join("\n  - ")}" unless delta[:removed].empty?
    unless delta[:changed].empty?
      formatted_changes = delta[:changed].map { |c| "  * #{c[:key]}: #{Xlsxrb::Quality::PublicApiSnapshot.describe_change(c[:expected], c[:actual])}" }
      messages << "Changed @api public symbols:\n#{formatted_changes.join("\n")}"
    end
    messages << "Added @api public symbols (run `bundle exec rake api:snapshot` if intentional):\n  + #{delta[:added].join("\n  + ")}" unless delta[:added].empty?

    assert_empty(messages, "#{messages.join("\n\n")}\n\nTo intentionally update the snapshot, run: bundle exec rake api:snapshot")
  end

  def test_snapshot_diff_detects_removals_changes_and_additions
    baseline = {
      "containers" => {
        "Xlsxrb::Demo" => { "kind" => "class", "deprecated" => false }
      },
      "members" => {
        "Xlsxrb::Demo#keep" => { "kind" => "method", "signatures" => ["() -> void"], "deprecated" => false },
        "Xlsxrb::Demo#drop" => { "kind" => "method", "signatures" => ["() -> String"], "deprecated" => false },
        "Xlsxrb::Demo#alter" => { "kind" => "method", "signatures" => ["(Integer) -> void"], "deprecated" => false }
      }
    }
    current = {
      "containers" => {
        "Xlsxrb::Demo" => { "kind" => "class", "deprecated" => false }
      },
      "members" => {
        "Xlsxrb::Demo#keep" => { "kind" => "method", "signatures" => ["() -> void"], "deprecated" => false },
        "Xlsxrb::Demo#alter" => { "kind" => "method", "signatures" => ["(String) -> void"], "deprecated" => false },
        "Xlsxrb::Demo#added" => { "kind" => "attr_reader", "signatures" => ["bool"], "deprecated" => false }
      }
    }

    delta = Xlsxrb::Quality::PublicApiSnapshot.diff(baseline, current)
    assert_equal(["Xlsxrb::Demo#drop"], delta[:removed])
    assert_equal(["Xlsxrb::Demo#added"], delta[:added])
    assert_equal(["Xlsxrb::Demo#alter"], delta[:changed].map { |c| c[:key] })
  end

  def test_snapshot_diff_covers_what_signatures_do_not_say
    baseline = {
      "constants" => { "Demo::LIMIT" => 10, "Demo::GONE" => 1 }, "constructors" => { "Demo" => { "name" => "required", "size" => "optional" } },
      "options" => { "Demo#style" => %w[bold italic] }, "to_h_keys" => { "Demo" => %w[name] }, "enums" => { "pane" => %w[bottom_left bottom_right] },
      "exceptions" => { "DemoError" => %w[StandardError Exception] }, "defaults" => { "Demo" => { "size" => 1 } }
    }
    current = {
      "constants" => { "Demo::LIMIT" => 11 }, "constructors" => { "Demo" => { "title" => "required", "size" => "optional" } },
      "options" => { "Demo#style" => %w[bold] }, "to_h_keys" => { "Demo" => %w[name title] }, "enums" => { "pane" => %w[bottom_left] },
      "exceptions" => { "DemoError" => %w[Exception] }, "defaults" => { "Demo" => { "size" => 2 } }
    }

    delta = Xlsxrb::Quality::PublicApiSnapshot.diff(baseline, current)
    assert_equal(["constant Demo::GONE"], delta[:removed])
    assert_equal([], delta[:added])
    assert_equal(
      {
        "ancestors of DemoError" => 'removed ["StandardError"], added []',
        "constant Demo::LIMIT" => "expected 10, actual 11",
        "constructor of Demo" => 'removed [["name", "required"]], added [["title", "required"]]',
        "defaults of Demo" => 'removed [["size", 1]], added [["size", 2]]',
        "enumeration pane" => 'removed ["bottom_right"], added []',
        "options of Demo#style" => 'removed ["italic"], added []',
        "to_h keys of Demo" => 'removed [], added ["title"]'
      },
      delta[:changed].to_h { |c| [c[:key], Xlsxrb::Quality::PublicApiSnapshot.describe_change(c[:expected], c[:actual])] }
    )
  end

  def test_extract_lists_the_public_constants_of_the_loaded_library
    Dir.mktmpdir do |dir|
      File.write(File.join(dir, "sample.rbs"), <<~RBS)
        class PublicApiSnapshotTest
          # The path of the snapshot.
          # @api public
          SNAPSHOT_PATH: String

          SIG_DIR: String

          # @api public
          class SampleRecord
            LIMIT: Integer

            # @api private
            INTERNAL: Integer

            HIDDEN: Integer
          end
        end
      RBS

      snap = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: dir)
      assert_equal(
        {
          "PublicApiSnapshotTest::SNAPSHOT_PATH" => SNAPSHOT_PATH,
          "PublicApiSnapshotTest::SampleRecord::BOUNDS" => { "row" => "0..7", "text" => [1.5, nil] },
          "PublicApiSnapshotTest::SampleRecord::LIMIT" => 10,
          "PublicApiSnapshotTest::SampleRecord::NAMES" => [":first", ":second"]
        },
        snap["constants"]
      )
    end
  end

  def test_extract_lists_the_ancestors_of_exceptions_without_modules
    Dir.mktmpdir do |dir|
      File.write(File.join(dir, "sample.rbs"), <<~RBS)
        class PublicApiSnapshotTest
          # @api public
          class SampleRecord
          end

          # @api public
          class SampleError < ArgumentError
          end
        end
      RBS

      snap = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: dir)
      assert_equal({ "PublicApiSnapshotTest::SampleError" => %w[ArgumentError StandardError Exception] }, snap["exceptions"])
    end
  end

  def test_extract_lists_the_options_of_each_method_that_takes_any_keyword
    Dir.mktmpdir do |dir|
      File.write(File.join(dir, "sample.rbs"), <<~RBS)
        module SampleApi
          # @api public
          class Builder
            def sort_state: (?String ref, **untyped opts) -> void
            def untold: (**untyped opts) -> void
            def plain: (?size: Integer) -> void
            def with: (**untyped changes) -> self
          end
        end
      RBS

      snap = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: dir)
      assert_equal(
        { "SampleApi::Builder#sort_state" => %w[case_sensitive column_sort conditions ref sort_method], "SampleApi::Builder#untold" => nil },
        snap["options"]
      )
    end
  end

  def test_constructor_keywords_say_how_each_parameter_is_given
    omit "The constructors that RBS runtime checks wrap do not name their keywords" if defined?(RBS::Test)

    api = Xlsxrb::Quality::PublicApiSnapshot
    assert_equal({ "name" => "required", "others" => "any other", "ref" => "positional", "size" => "optional" }, api.constructor_keywords(SampleRecord))
    refute(api.made_without_arguments?(SampleRecord))
    refute(api.made_without_arguments?(SampleError))
    assert(api.made_without_arguments?(Xlsxrb::Elements::Font))
    refute(api.made_without_arguments?(Xlsxrb::Elements::Cell))
  end

  def test_to_h_keys_include_the_attributes_that_to_h_leaves_out
    omit "Gives attributes values that the signatures do not allow, which RBS runtime checks reject" if defined?(RBS::Test)

    api = Xlsxrb::Quality::PublicApiSnapshot
    assert_equal({}, Xlsxrb::Elements::Hyperlink.new.to_h)
    assert_equal(%w[display location ref tooltip url], api.to_h_keys(Xlsxrb::Elements::Hyperlink))
    assert_equal(%w[runs], api.to_h_keys(Xlsxrb::Elements::RichText))
    refute_includes(api.to_h_keys(Xlsxrb::Elements::Column), "errors")
    assert_empty(%w[paragraphs text] - api.to_h_keys(Xlsxrb::Elements::Shape))
  end

  def test_plain_value_is_the_same_in_every_run
    api = Xlsxrb::Quality::PublicApiSnapshot
    assert_equal([nil, true, 1, 1.5, "a", ":a", "Infinity", "0.0..", "/a/i"], api.plain_value([nil, true, 1, 1.5, "a", :a, Float::INFINITY, (0.0..), /a/i]))
    assert_equal({ "a" => 1, "b" => { "Xlsxrb::Elements::CellError" => { "code" => "#N/A" } } }, api.plain_value({ b: Xlsxrb::Elements::CellError::NA, a: 1 }))
    assert_equal("Object", api.plain_value(Object.new))
  end

  def test_extract_inherits_api_public_from_containers_and_excludes_private_members
    Dir.mktmpdir do |dir|
      File.write(File.join(dir, "sample.rbs"), <<~RBS)
        module SampleApi
          # @api public
          class Thing
            attr_reader name: String

            # @api private
            attr_reader secret: String

            def initialize: (String name) -> void
            def call: () -> void
            alias run call

            # @api private
            def internal: () -> void

            private

            def hidden_helper: () -> void
          end
        end
      RBS

      snap = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: dir)
      assert_equal(["SampleApi::Thing"], snap["containers"].keys)
      assert_equal(
        %w[SampleApi::Thing#call SampleApi::Thing#name SampleApi::Thing#run],
        snap["members"].keys
      )
    end
  end

  def test_extract_lists_a_class_under_another_name_with_the_members_of_the_class
    Dir.mktmpdir do |dir|
      File.write(File.join(dir, "sample.rbs"), <<~RBS)
        module SampleApi
          # @deprecated Use Thing.
          # @api public
          class OldThing = Thing

          # @api private
          class HiddenThing = Thing

          class UnmarkedThing = Thing

          # @api public
          class Thing
            attr_reader name: String

            def self.build: () -> Thing

            # @api private
            def internal: () -> void
          end

          # @api public
          class ThingList
            def size: () -> Integer
          end
        end
      RBS

      snap = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: dir)
      assert_equal(
        { "SampleApi::OldThing" => { "kind" => "class", "deprecated" => true }, "SampleApi::Thing" => { "kind" => "class", "deprecated" => false },
          "SampleApi::ThingList" => { "kind" => "class", "deprecated" => false } },
        snap["containers"]
      )
      assert_equal(
        %w[SampleApi::OldThing#name SampleApi::OldThing.build SampleApi::Thing#name SampleApi::Thing.build SampleApi::ThingList#size],
        snap["members"].keys
      )
      assert_equal(snap["members"]["SampleApi::Thing#name"], snap["members"]["SampleApi::OldThing#name"])
    end
  end

  def test_committed_snapshot_covers_what_signatures_do_not_say
    snapshot = JSON.parse(File.read(SNAPSHOT_PATH, encoding: Encoding::UTF_8))

    assert_equal(Xlsxrb::MAX_ROW, snapshot.dig("constants", "Xlsxrb::MAX_ROW"))
    # A release changes the version and no API.
    assert_equal("String", snapshot.dig("constants", "Xlsxrb::VERSION"))
    # This one depends on the machine.
    assert_equal("Integer", snapshot.dig("constants", "Xlsxrb::DEFAULT_COMPRESSION_THREADS"))
    refute(snapshot["constants"].key?("Xlsxrb::VALID_SHEET_STATES"))
    refute(snapshot["constants"].key?("Xlsxrb::DslHelpers::TABLE_KEYS"))
    assert_equal("required", snapshot.dig("constructors", "Xlsxrb::Elements::Cell", "row_index"))
    assert_equal("optional", snapshot.dig("constructors", "Xlsxrb::Elements::Cell", "value"))
    assert_includes(snapshot.dig("to_h_keys", "Xlsxrb::StreamRow"), "cells")
    assert_includes(snapshot.dig("enums", "border_style"), "thin")
    assert_equal(%w[Xlsxrb::EncryptedFileError Xlsxrb::Error StandardError Exception], snapshot.dig("exceptions", "Xlsxrb::InvalidPasswordError"))
    assert_equal({ "state" => ":frozen" }, snapshot.dig("defaults", "Xlsxrb::Elements::FreezePane"))

    without_table = snapshot["options"].select { |_name, keys| keys.nil? }.keys
    assert_empty(without_table, "Name the table that checks the options of these methods in PublicApiSnapshot.option_tables")
  end

  def test_committed_snapshot_covers_inherited_public_readers_and_excludes_internals
    expected = JSON.parse(File.read(SNAPSHOT_PATH, encoding: Encoding::UTF_8))
    members = expected.fetch("members")

    %w[
      Xlsxrb::Elements::Workbook#sheets
      Xlsxrb::Elements::Workbook#[]
      Xlsxrb::Elements::Workbook#length
      Xlsxrb::Elements::Worksheet#rows
      Xlsxrb::Elements::Worksheet#name
      Xlsxrb::Elements::Cell#value
      Xlsxrb::Elements::Row#cells
      Xlsxrb::Elements::Column#width
      Xlsxrb::Elements::Image#data
      Xlsxrb::StreamRow#index
      Xlsxrb::StreamWriter#style
    ].each do |key|
      assert(members.key?(key), "Expected #{key} to be present in public_api_snapshot.json")
    end

    %w[
      Xlsxrb.build_worksheet
      Xlsxrb::StreamSheet#close
      Xlsxrb::Elements::Styles#_add_font
      Xlsxrb::Elements::Cell#init_fast
    ].each do |key|
      refute(members.key?(key), "Expected internal member #{key} to be excluded from public_api_snapshot.json")
    end
  end
end
