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
end
