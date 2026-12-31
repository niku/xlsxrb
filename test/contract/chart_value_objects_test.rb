# frozen_string_literal: true

require "test_helper"
require_relative "../support/chart_samples"

# What ADR 0061 says of value objects, checked for every keyword of every part of a chart.
class ChartValueObjectsTest < Test::Unit::TestCase
  PARTS = ChartSamples::PARTS
  TYPES = %i[bar line area pie doughnut scatter radar bubble stock surface bar3d line3d area3d pie3d surface3d of_pie].freeze
  CELLS = "S!$B$2:$B$4"

  # The keywords that a part needs beside another one, by its kind.
  COMPANIONS = {
    display_units: { built_in_unit: :thousands }, data_point: { index: 0 }, data_label: { index: 0 }, legend_entry: { index: 0 }, pivot_format: { index: 0 }, band_format: { index: 0 },
    trendline: { type: :linear }, error_bars: { value: 2 }, series: { values: CELLS }
  }.freeze
  # The values that a sample by the type of the keyword does not fit, by the keyword.
  VALUES = {
    %i[font color] => "0000FF", %i[title_font color] => "0000FF", %i[view_3d height_percent] => 50, %i[view_3d depth_percent] => 50,
    %i[series name] => "Sales", %i[series categories] => "S!$A$2:$A$4", %i[series values] => CELLS, %i[series bubble_sizes] => CELLS, %i[error_bars plus] => CELLS, %i[error_bars minus] => CELLS,
    # The caches are read from the cells.
    %i[series categories_cache] => nil, %i[series values_cache] => nil, %i[series name_cache] => nil, %i[series bubble_sizes_cache] => nil
  }.freeze
  # The place is given as a whole.
  PLACE = %i[from_column from_row to_column to_row width_emu height_emu from_column_offset from_row_offset to_column_offset to_row_offset].freeze

  # The keywords whose false is not stated in a file.
  UNSTATED = %i[frame_no_group delete].freeze
  # The flags that are on when nothing is said of them.
  ON = %i[locks_with_sheet prints_with_sheet].freeze
  # What a chart holds in another place: the type and the grouping that its series have in common are those of the
  # chart, and a second axis that is the only one is the first.
  MOVED = [[[:series], :type], [[:series], :grouping], [[:series], :secondary_axis]].freeze

  # Returns the workbook that has each of +charts+ on its sheet, as a block.
  def self.definition(charts)
    lambda do |workbook|
      workbook.sheet("S") do |sheet|
        [["", "Sales"], ["a", 1], ["b", 2.5], ["c", 3]].each { |cells| sheet.row(cells) }
        charts.each { |options| sheet.chart(**options) }
      end
    end
  end

  # Returns the charts of the workbook that +charts+ describe: as it was built, loaded from its file, and loaded from
  # the file that a stream writes.
  def self.made(charts)
    definition = definition(charts)
    built = Xlsxrb.build(&definition)
    [built, Xlsxrb.load(StringIO.new(Xlsxrb.write(built))), Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition)))].map { |workbook| workbook.sheet("S").charts }
  end

  # Returns the charts of the samples as {made} does.
  def self.made_samples
    @made_samples ||= made(samples.compact.values)
  end

  # Returns +chart+ without the texts of its cells, which a stream does not have.
  def self.without_caches(chart)
    chart.with(series: chart.series&.map { |series| series.with(categories_cache: nil, values_cache: nil, name_cache: nil, bubble_sizes_cache: nil) })
  end

  # Returns the options of one chart for each keyword of each part, with the first type of chart that takes it, by the
  # path of the keyword. The RBS runtime checks take minutes for all of them, so they get one in forty.
  def self.samples
    @samples ||= all_samples.each_slice(defined?(RBS::Test) ? 40 : 1).to_h(&:first).transform_values { |given| options_for(completed(:chart, given)) }
  end

  def self.all_samples
    {}.tap do |samples|
      ChartSamples.each_part do |kind, path, place|
        PARTS.fetch(kind).fetch(:keys).each_with_index do |key, index|
          next if kind == :chart && (PLACE.include?(key) || key == :series)

          value = VALUES.fetch([kind, key]) { ChartSamples.value(kind, key, index + 2, plain: true) }
          next if value.nil?

          samples[[*path, key]] = place.call({ key => value })
        end
      end
    end
  end

  # Returns a part with what it needs, and the same of the parts inside it.
  def self.completed(kind, given)
    parts = PARTS.fetch(kind).fetch(:parts)
    inner = given.to_h do |key, value|
      next [key, value] unless parts.key?(key)

      [key, value.is_a?(Array) ? value.map { |item| completed(parts.fetch(key), item) } : completed(parts.fetch(key), value)]
    end
    return inner if inner.key?(:custom_unit)

    inner = { type: :date, **inner } if inner.keys.any?(/_time_unit\z/)
    { **COMPANIONS.fetch(kind, {}), **inner }
  end

  def self.options_for(given)
    series = [{ values: CELLS, name: "S!$B$1", categories: "S!$A$2:$A$4", **given.fetch(:series, [{}]).first }]
    series << { values: CELLS, secondary_axis: true } if given.key?(:secondary_value_axis)
    given = { **given, series: series }
    return given if given[:type]

    TYPES.each do |type|
      Xlsxrb.build(&definition([{ type: type, **given }]))
      return { type: type, **given }
    rescue ArgumentError
      next
    end
    nil
  end

  # Returns where +held+, the Hash of a part of a chart, does not have what +given+ has.
  def missing(given, held, path = [])
    case given
    when Hash
      return [path] unless held.is_a?(Hash)

      given.flat_map { |key, value| missing(value, held[key], [*path, key]) }
    when Array
      return [path] unless held.is_a?(Array) && held.size == given.size

      given.zip(held).flat_map { |value, of_file| missing(value, of_file, path) }
    else
      held = held[:rgb] if held.is_a?(Hash) && held.keys == %i[rgb transforms]
      held = false if held.nil? && UNSTATED.include?(path.last)
      given == held ? [] : [[*path, given, held]]
    end
  end

  test "every keyword of every part of a chart is one that a type of chart takes" do
    assert_equal([], self.class.samples.filter_map { |path, options| path unless options })
  end

  test "a built chart, the one that is loaded from its file, and the one of a stream are equal and hold what was given" do
    samples = self.class.samples.compact
    built, loaded, streamed = self.class.made_samples
    assert_equal([samples.size] * 3, [built, loaded, streamed].map(&:size))
    samples.each_with_index do |(path, options), index|
      assert_equal(built[index], loaded[index], path.inspect)
      assert_equal(self.class.without_caches(built[index]), streamed[index], path.inspect)
      assert_equal([], missing(options, built[index].to_h), path.inspect) unless MOVED.include?(path)
    end
  end

  test "chart makes a chart equal to the one that was read from its to_h" do
    read = self.class.made_samples[1]
    definition = self.class.definition(read.map(&:to_h))
    built = Xlsxrb.build(&definition).sheet("S").charts
    streamed = Xlsxrb.load(StringIO.new(Xlsxrb.write(&definition))).sheet("S").charts
    self.class.samples.compact.keys.each_with_index { |path, index| assert_equal([read[index]] * 2, [built[index], streamed[index]], path.inspect) }
  end

  test "each type of chart is equal when it is built, loaded, and streamed" do
    omit "Takes minutes with the RBS runtime checks, which other tests give the same charts" if defined?(RBS::Test)

    [*TYPES, :column, :column3d, :combo].each do |type|
      options = { type: type, title: "T", legend: { position: :bottom }, data_labels: ({ show_value: true } unless %i[surface surface3d].include?(type)), series: [{ values: CELLS, name: "S!$B$1", categories: "S!$A$2:$A$4" }] * 2 }.compact
      (built,), (loaded,), (streamed,) = self.class.made([options])
      assert_equal(built, loaded, type.inspect)
      assert_equal(self.class.without_caches(built), streamed, type.inspect)
      assert_equal([[built]] * 3, self.class.made([built.to_h]), type.inspect)
      assert_equal([[1, 2.5, 3]] * 2, built.series.map(&:values_cache))
    end
  end

  test "the attributes of the class of a part are the keywords that the part takes" do
    PARTS.group_by { |_kind, spec| spec.fetch(:class) }.each do |name, kinds|
      klass = Xlsxrb::Elements.const_get(name)
      next unless klass.include?(Xlsxrb::Elements::ChartRecord)

      taken = kinds.flat_map { |_kind, spec| spec.fetch(:keys) }.uniq
      assert_equal(klass.const_get(:VALUE_ATTRIBUTES).sort, taken.sort, name.inspect)
      flags = kinds.flat_map { |_kind, spec| spec.fetch(:values).select { |_key, type| type == :boolean }.keys }.uniq
      flags.each { |flag| assert_equal([[false, true], ON.include?(flag)], [[false, true].map { |given| klass.new(flag => given).public_send(:"#{flag}?") }, klass.new.public_send(:"#{flag}?")], "#{name} #{flag}") }
      lists = klass.const_get(:VALUE_LISTS)
      # A chart without legend: has one (ADR 0067).
      taken -= [:legend] if name == :Chart
      (taken - flags).each { |key| assert_equal([(lists.include?(key) ? [] : nil)], [klass.new.public_send(key)], "#{name} #{key}") }
    end
  end

  test "every part of a chart can be shared between Ractors" do
    assert_true(self.class.made_samples.flatten.all? { |chart| Ractor.shareable?(chart) })
    ChartSamples.each_part { |kind, _path, _place| assert_true(Ractor.shareable?(ChartSamples.part(kind, 1)), kind.inspect) }
  end

  test "a built chart holds the texts of its cells as its file has them" do
    omit "Takes minutes with the RBS runtime checks, which other tests give the same charts" if defined?(RBS::Test)

    rich = Xlsxrb::Elements::RichText.new(runs: [{ text: "ri" }, { text: "ch" }])
    formula = ->(**options) { Xlsxrb::Elements::Formula.new(expression: "1+1", **options) }
    columns = [["Cat", "S_x0041_les\r\nX", rich, nil, true, "a\tb"], [Date.new(2020, 1, 1), 1.5, 10**20, false, Time.utc(2020, 1, 1, 12), 0.1 + 0.2], [formula.call(cached_value: 2), formula.call, formula.call(cached_value: "x"), "", "12", 1e-7]]
    [false, true].each do |date1904|
      content = lambda do |workbook|
        workbook.workbook_properties(date1904: true) if date1904
        workbook.sheet("A'b") do |sheet|
          columns.transpose.each { |cells| sheet.row(cells) }
          %w[A1:A6 A2:A6 B1:B6 C1:C6 A1:C1 A3:C3 A:A A1:A900 E1:E3].each do |range|
            %i[line scatter].each { |type| sheet.chart(type: type, title: "a_x0041_b\r\nc", series: [{ name: range, categories: range, values: range }, { name: "=A1", values: "O!A1:A3", categories: "Nope!A1:A2" }]) }
          end
        end
        workbook.sheet("O") { |sheet| 3.times { |index| sheet.row([index]) } }
      end
      built = Xlsxrb.build(&content)
      loaded = Xlsxrb.load(StringIO.new(Xlsxrb.write(built)))
      built.sheets[0].charts.zip(loaded.sheets[0].charts).each { |one, other| assert_equal(one, other, one.series[0].values) }
      assert_equal([[0, 1, 2], ["Cat"]], built.sheets[0].charts[0].series[1].then { |series| [series.values_cache, series.name_cache] })
    end
  end

  test "a title without a text is the one that Excel makes, and keeps its look" do
    title = { fill: { none: true }, overlay: true }
    built, loaded, streamed = self.class.made([{ type: :line, title: title, series: [{ values: CELLS, name: "Sales" }] }, { type: :line, title: { text: "" }, series: [{ values: CELLS }] }])
    assert_equal(Xlsxrb::Elements::ChartTitle.new(**title), built[0].title)
    assert_equal("", built[1].title.text)
    assert_equal([built.map(&:title)] * 2, [loaded, streamed].map { |charts| charts.map(&:title) })
    assert_equal(Xlsxrb::Elements::ChartTitle.new(text: "T", **title), loaded[0].with(title: "T").title)
  end

  test "a chart whose series are all on the second axis holds it as its value axis" do
    options = { type: :line, secondary_value_axis: { min: 1, title: "V" }, series: [{ values: CELLS, secondary_axis: true }] }
    built, loaded, streamed = self.class.made([options]).map(&:first)
    assert_equal([built, self.class.without_caches(built)], [loaded, streamed])
    assert_equal([1.0, "V", nil], [built.value_axis.min, built.value_axis.title.text, built.secondary_value_axis])
    assert_equal([built, built, self.class.without_caches(built)], self.class.made([built.with(series: built.series.map { |series| series.with(values_cache: nil) }).to_h]).map(&:first))
  end
end
