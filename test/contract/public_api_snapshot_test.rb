# frozen_string_literal: true

require "test_helper"
require "json"
require_relative "../support/public_api_snapshot"

class PublicApiSnapshotTest < Test::Unit::TestCase
  SNAPSHOT_PATH = File.expand_path("../fixtures/public_api_snapshot.json", __dir__)
  SIG_DIR = File.expand_path("../../sig/generated", __dir__)

  def test_public_api_matches_committed_snapshot
    assert_path_exist(SNAPSHOT_PATH, "Missing public API snapshot fixture; run `bundle exec rake api:snapshot`")

    expected = JSON.parse(File.read(SNAPSHOT_PATH, encoding: Encoding::UTF_8))
    actual = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: SIG_DIR)
    delta = Xlsxrb::Quality::PublicApiSnapshot.diff(expected, actual)

    messages = []
    messages << "Removed @api public symbols (use Xlsxrb::Deprecation first unless removing deprecated APIs):\n  - #{delta[:removed].join("\n  - ")}" unless delta[:removed].empty?
    unless delta[:changed].empty?
      formatted_changes = delta[:changed].map { |c| "  * #{c[:key]}:\n      expected: #{c[:expected].inspect}\n      actual:   #{c[:actual].inspect}" }
      messages << "Changed @api public signatures:\n#{formatted_changes.join("\n")}"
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
