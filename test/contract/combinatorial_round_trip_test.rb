# frozen_string_literal: true

require "test_helper"
require "tempfile"
require_relative "../support/combinatorial_matrix"
require_relative "../support/xsd_validator"
require_relative "../support/excel_rules"

class CombinatorialRoundTripTest < Test::Unit::TestCase
  Matrix = Xlsxrb::TestSupport::CombinatorialMatrix

  def test_covering_array_covers_all_feature_pairs_and_shrinks_failures
    features = Matrix::FEATURE_NAMES
    cases = Matrix.covering_array(features)

    assert_operator(cases.size, :<=, 16, "2-wise covering array should remain compact (got #{cases.size} cases)")

    features.combination(2).each do |f1, f2|
      seen_pairs = cases.to_h { |selected| [[selected.include?(f1), selected.include?(f2)], true] }
      assert_equal(4, seen_pairs.size, "Missing 2-wise combination for pair (#{f1}, #{f2}): #{seen_pairs.keys.inspect}")
    end

    minimal = Matrix.minimize_failing_features(features) do |subset|
      subset.include?(:tables) && subset.include?(:date1904)
    end
    assert_equal(%i[date1904 tables], minimal.sort)
  end

  def test_dsl_authoring_methods_are_registered_in_combinatorial_matrix
    builder_methods = Xlsxrb::WorkbookBuilder.public_instance_methods(false) +
                      Xlsxrb::WorksheetBuilder.public_instance_methods(false)
    registered = Matrix.covered_dsl_methods + Matrix::NON_FEATURE_DSL_METHODS

    unregistered = builder_methods.uniq.reject { |m| registered.include?(m) || m.to_s.include?("__RBS_TEST_") }
    assert_empty(
      unregistered,
      "New DSL method(s) missing from CombinatorialMatrix::FEATURE_DSL_COVERAGE or NON_FEATURE_DSL_METHODS: #{unregistered.inspect}"
    )
  end

  def test_pairwise_combinatorial_matrix_round_trip_xsd_and_excel_rules
    cases = Matrix.covering_array

    cases.each_with_index do |features, idx|
      stream_out = Matrix.build_workbook_bytes(features, mode: :stream)
      build_out = Matrix.build_workbook_bytes(features, mode: :build)

      stream_snap = Matrix.semantic_snapshot(stream_out[:bytes], password: stream_out[:password])
      build_snap = Matrix.semantic_snapshot(build_out[:bytes], password: build_out[:password])

      assert_equal(
        build_snap,
        stream_snap,
        lambda do
          min_pair = Matrix.minimize_failing_features(features) do |sub|
            s1 = Matrix.build_workbook_bytes(sub, mode: :stream)
            s2 = Matrix.build_workbook_bytes(sub, mode: :build)
            Matrix.semantic_snapshot(s1[:bytes], password: s1[:password]) !=
              Matrix.semantic_snapshot(s2[:bytes], password: s2[:password])
          end
          "Case ##{idx} streaming vs in-memory mismatch; minimal reproducing features=#{min_pair.inspect}"
        end
      )

      # 2-stage round trip: load -> write -> load
      loaded = Xlsxrb.load(StringIO.new(stream_out[:bytes]), password: stream_out[:password])
      resaved_io = StringIO.new
      Xlsxrb.write(resaved_io, without_kept_parts(loaded), password: stream_out[:password])
      resaved_bytes = resaved_io.string.b
      resaved_snap = Matrix.semantic_snapshot(resaved_bytes, password: stream_out[:password])

      assert_equal(
        stream_snap,
        resaved_snap,
        lambda do
          min_pair = Matrix.minimize_failing_features(features) do |sub|
            out = Matrix.build_workbook_bytes(sub, mode: :stream)
            before = Matrix.semantic_snapshot(out[:bytes], password: out[:password])
            wb = Xlsxrb.load(StringIO.new(out[:bytes]), password: out[:password])
            io = StringIO.new
            Xlsxrb.write(io, wb, password: out[:password])
            after = Matrix.semantic_snapshot(io.string.b, password: out[:password])
            before != after
          end
          "Case ##{idx} 2-stage round-trip mismatch; minimal reproducing features=#{min_pair.inspect}"
        end
      )

      next if stream_out[:password]

      [
        ["stream", stream_out[:bytes]],
        ["build", build_out[:bytes]],
        ["resaved", resaved_bytes]
      ].each do |label, bytes|
        xsd_errors = XsdValidator.check(bytes)
        assert_empty(xsd_errors, "Case ##{idx} (#{label}, features=#{features.inspect}) failed XSD validation")

        rule_violations = ExcelRules.check(bytes)
        assert_empty(rule_violations, "Case ##{idx} (#{label}, features=#{features.inspect}) violated ExcelRules: #{rule_violations.join("; ")}")
      end
    end
  end

  # xsd:boolean takes "true" and "false" as well as "1" and "0", and an element of a chart that is a
  # flag is true without a value. Other libraries write them so.
  def test_flags_written_as_words_are_read_as_flags_written_as_digits
    schemas = %w[sml dml-chart dml-main dml-spreadsheetDrawing].map { |name| File.read(File.expand_path("../fixtures/xsd/#{name}.xsd", __dir__)) }
    types = schemas.flat_map { |schema| schema.scan(/<xsd:attribute name="(\w+)" type="([\w:]+)"/) }.uniq.group_by(&:first)
    attributes = types.filter_map { |name, pairs| name if pairs == [[name, "xsd:boolean"]] }.join("|")
    elements = schemas.flat_map { |schema| schema.scan(/<xsd:element name="(\w+)" type="CT_Boolean"/) }.uniq.join("|")
    bytes = Matrix.build_workbook_bytes(Matrix::FEATURE_NAMES - [:encryption])[:bytes]
    words = { "1" => "true", "0" => "false" }
    changed = 0
    { "true" => ' val="true"', "no value" => "" }.each do |label, flag|
      rewritten = with_rewritten_parts(bytes) do |xml|
        xml = xml.gsub(/ (#{attributes})="([01])"/) { (changed += 1) && " #{::Regexp.last_match(1)}=\"#{words[::Regexp.last_match(2)]}\"" }
        xml.gsub(/<c:(#{elements}) val="([01])"/) { (changed += 1) && (::Regexp.last_match(2) == "1" ? "<c:#{::Regexp.last_match(1)}#{flag}" : "<c:#{::Regexp.last_match(1)} val=\"false\"") }
      end
      expected, actual = [bytes, rewritten].map { |file| Xlsxrb.load(StringIO.new(file)) }
      assert_equal(expected.sheets, actual.sheets, label)
      assert_equal([expected.styles, expected.workbook_view, expected.workbook_protection], [actual.styles, actual.workbook_view, actual.workbook_protection], label)
    end
    assert_operator(changed, :>, 60)
  end

  private

  # Returns the file +bytes+ with the text of each XML part replaced by the result of the block.
  def with_rewritten_parts(bytes)
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes), &:read_all)
    Tempfile.create(["rewritten", ".xlsx"]) do |file|
      generator = Xlsxrb::Ooxml::ZipGenerator.new(file.path)
      parts.each { |name, content| generator.add_entry(name, name.end_with?(".xml") ? yield(content) : content) }
      generator.generate
      File.binread(file.path)
    end
  end

  # Yields +value+ and each value object that it holds.
  def each_value_object(value, &)
    case value
    when Array then value.each { |item| each_value_object(item, &) }
    when Hash then value.each_value { |item| each_value_object(item, &) }
    when Xlsxrb::Elements::ValueObject, Xlsxrb::Elements::Worksheet
      yield value if value.is_a?(Xlsxrb::Elements::ValueObject)
      value.instance_variables.each { |name| each_value_object(value.instance_variable_get(name), &) }
    end
  end

  test "with takes the Hash of every object that Excel wrote" do
    count = 0
    Dir[File.expand_path("../fixtures/excel/*.xlsx", __dir__)].each do |path|
      warnings = capture_warnings do
        each_value_object(Xlsxrb.load(path).sheets) do |object|
          count += 1
          assert_equal(object, object.with(**object.to_h), "#{File.basename(path)}: #{object.class}") if object.respond_to?(:with)
        end
      end
      assert_equal("", warnings)
    end
    assert_operator(count, :>, 500)
  end

  test "bars and columns that a chart becomes with a new type are those of a new chart" do
    series = [{ categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2" }]
    build = ->(type) { Xlsxrb.build { |w| w.sheet("S") { |s| s.chart(type: type, series: series) } } }
    chart_of = ->(workbook) { workbook.sheets.first.charts.first }
    look = ->(chart) { chart.to_h.slice(:type, :bar_direction, :grouping) }
    { bar: :column, line: :column, area: :bar, bar3d: :column3d, line3d: :bar3d }.each do |before, after|
      workbook = build[before]
      changed = workbook.with(sheets: [workbook.sheets.first.with(charts: [chart_of[workbook].with(type: after)])])
      assert_equal(look[chart_of[build[after]]], look[chart_of[Xlsxrb.load(StringIO.new(Xlsxrb.write(changed)))]], "#{before} to #{after}")
    end
    chart = chart_of[build[:bar]]
    assert_equal(:bar, chart.with(type: :column, bar_direction: :bar).bar_direction)
    assert_equal(:standard, chart_of[build[:line]].with(type: :column3d, grouping: :standard).grouping)
    column = chart_of[build[:column]]
    assert_equal(column, column.with(**column.to_h))
  end

  test "the horizontal axis of a scatter chart has the keywords of an axis with numbers" do
    axis = { cross_between: :mid_category, display_units: { built_in_unit: :thousands } }
    write = ->(type) { ->(w) { w.sheet("S") { |s| s.chart(type: type, series: [{ categories: "S!$A$1:$A$2", values: "S!$B$1:$B$2" }], category_axis: axis) } } }
    held = Xlsxrb.load(StringIO.new(Xlsxrb.write(&write[:scatter]))).sheets.first.charts.first.category_axis
    assert_equal(%i[mid_category thousands], [held.cross_between, held.display_units.built_in_unit])
    assert_equal(held, Xlsxrb.build(&write[:scatter]).sheets.first.charts.first.category_axis.with(**held.to_h))
    assert_raise(ArgumentError) { Xlsxrb.build(&write[:line]) }
  end
end
