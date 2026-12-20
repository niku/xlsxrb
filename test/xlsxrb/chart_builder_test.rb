# frozen_string_literal: true

require "test_helper"

class ChartBuilderTest < Test::Unit::TestCase
  cover Xlsxrb::ChartBuilder

  test "chart_builder builds standard bar chart options" do
    builder = Xlsxrb::ChartBuilder.new
    builder.type = :bar
    builder.title = "Q1 Revenue"
    assert_nil(builder.legend(position: :right))
    builder.style = 10
    builder.plot_visible_only = true
    builder.display_blanks_as = :zero
    builder.show_legend_key = false

    assert_equal(:bar, builder.type)
    assert_equal("Q1 Revenue", builder.title)
    assert_equal({ position: :right }, builder.legend)
    assert_equal(10, builder.style)
    assert_equal(true, builder.plot_visible_only?)
    assert_equal(:zero, builder.display_blanks_as)
    assert_equal(false, builder.show_legend_key?)
    assert_false(builder.respond_to?(:plot_visible_only))
    assert_false(builder.respond_to?(:show_legend_key))

    ret_s1 = builder.series do |s|
      s.name = "Target"
      s.categories = "Sheet1!$A$2:$A$5"
      s.values = "Sheet1!$B$2:$B$5"
      assert_nil(s.fill(color: "00AA00"))
      s.smooth = false

      assert_equal("Target", s.name)
      assert_equal("Sheet1!$A$2:$A$5", s.categories)
      assert_equal("Sheet1!$B$2:$B$5", s.values)
      assert_equal({ color: "00AA00" }, s.fill)
      assert_equal(false, s.smooth?)
      assert_false(s.respond_to?(:smooth))
    end
    assert_nil(ret_s1)

    # Keyword argument series overload
    ret_s2 = builder.series(name: "Actual", values: "Sheet1!$C$2:$C$5")
    assert_nil(ret_s2)

    opts = builder.options
    assert_equal(:bar, opts[:type])
    assert_equal("Q1 Revenue", opts[:title])
    assert_equal({ position: :right }, opts[:legend])
    assert_equal(10, opts[:style])
    assert_equal(true, opts[:plot_visible_only])
    assert_equal(:zero, opts[:display_blanks_as])
    assert_equal(false, opts[:show_legend_key])
    assert_equal(2, opts[:series].size)
    assert_equal(2, builder.series.size)

    s1 = opts[:series][0]
    assert_equal("Target", s1[:name])
    assert_equal("Sheet1!$A$2:$A$5", s1[:categories])
    assert_equal("Sheet1!$B$2:$B$5", s1[:values])
    assert_equal({ color: "00AA00" }, s1[:fill])
    assert_equal(false, s1[:smooth])

    s2 = opts[:series][1]
    assert_equal("Actual", s2[:name])
    assert_equal("Sheet1!$C$2:$C$5", s2[:values])
  end

  test "chart_builder direct setters and title kwargs" do
    builder = Xlsxrb::ChartBuilder.new
    builder.legend = "bottom"
    builder.plot_area = "custom_plot_area"
    builder.chart_space = "custom_space"
    builder.category_axis = "cat_axis_spec"
    builder.value_axis = "val_axis_spec"
    builder.view3d = "standard_3d"
    builder.data_labels = "show_val"

    opts = builder.options
    assert_equal("bottom", opts[:legend])
    assert_equal("bottom", builder.legend)
    assert_equal("custom_plot_area", opts[:plot_area])
    assert_equal("custom_plot_area", builder.plot_area)
    assert_equal("custom_space", opts[:chart_space])
    assert_equal("custom_space", builder.chart_space)
    assert_equal("cat_axis_spec", opts[:category_axis])
    assert_equal("cat_axis_spec", builder.category_axis)
    assert_equal("val_axis_spec", opts[:value_axis])
    assert_equal("val_axis_spec", builder.value_axis)
    assert_equal("standard_3d", opts[:view3d])
    assert_equal("standard_3d", builder.view3d)
    assert_equal("show_val", opts[:data_labels])
    assert_equal("show_val", builder.data_labels)

    # title(**kwargs)
    assert_nil(builder.title(text: "Sales", font: { size: 1400 }))
    assert_equal({ text: "Sales", font: { size: 1400 } }, builder.title)

    # series= direct array assignment
    builder.series = [{ name: "S1" }]
    assert_equal([{ name: "S1" }], builder.series)

    # Empty builder returns [] for series
    b_empty = Xlsxrb::ChartBuilder.new
    assert_equal([], b_empty.series)
  end

  test "series_builder advanced properties and shapes" do
    sb = Xlsxrb::ChartBuilder::SeriesBuilder.new
    sb.name = "Line1"
    assert_nil(sb.marker(symbol: :circle, size: 5))
    assert_nil(sb.line(color: "FF0000", width: 2.25))
    assert_nil(sb.trendline(type: :linear))
    assert_nil(sb.data_labels(show_val: true))
    sb.shape = :pyramid
    sb.type = :scatter

    assert_equal("Line1", sb.name)
    assert_equal({ symbol: :circle, size: 5 }, sb.marker)
    assert_equal({ color: "FF0000", width: 2.25 }, sb.line)
    assert_equal({ type: :linear }, sb.trendline)
    assert_equal({ show_val: true }, sb.data_labels)
    assert_equal(:pyramid, sb.shape)
    assert_equal(:scatter, sb.type)

    opts = sb.options
    assert_equal("Line1", opts[:name])
    assert_equal({ symbol: :circle, size: 5 }, opts[:marker])
    assert_equal({ color: "FF0000", width: 2.25 }, opts[:line])
    assert_equal({ type: :linear }, opts[:trendline])
    assert_equal({ show_val: true }, opts[:data_labels])
    assert_equal(:pyramid, opts[:shape])
    assert_equal(:scatter, opts[:type])

    # Direct setters
    sb.marker = "none"
    assert_equal("none", sb.marker)
    sb.fill = "blue"
    assert_equal("blue", sb.fill)
    sb.line = "dashed"
    assert_equal("dashed", sb.line)
    sb.trendline = "exponential"
    assert_equal("exponential", sb.trendline)
    sb.data_labels = "all"
    assert_equal("all", sb.data_labels)
  end

  test "chart_builder secondary value axis and series axis binding" do
    builder = Xlsxrb::ChartBuilder.new
    builder.type = :combo
    assert_nil(builder.secondary_value_axis(title: "Secondary Units", major_gridlines: false))

    builder.series do |s|
      s.name = "Primary Bar"
      s.values = "Sheet1!$B$2:$B$10"
    end

    builder.series do |s|
      s.name = "Secondary Line"
      s.type = :line
      s.values = "Sheet1!$C$2:$C$10"
      s.axis = :secondary
      assert_equal(:secondary, s.axis)
    end

    builder.series do |s|
      s.name = "Tertiary Series"
      s.axis = :secondary
    end

    opts = builder.options
    assert_equal(:combo, opts[:type])
    assert_equal({ title: "Secondary Units", major_gridlines: false }, opts[:secondary_value_axis])
    assert_equal(3, opts[:series].size)
    assert_nil(opts[:series][0][:secondary_axis])
    assert_equal(:secondary, opts[:series][1][:axis])
    assert_equal(true, opts[:series][1][:secondary_axis])
    assert_equal(:secondary, opts[:series][2][:axis])
    assert_equal(true, opts[:series][2][:secondary_axis])

    # Direct setter test
    b2 = Xlsxrb::ChartBuilder.new
    b2.secondary_value_axis = "sec_axis_spec"
    assert_equal("sec_axis_spec", b2.options[:secondary_value_axis])
    assert_equal("sec_axis_spec", b2.secondary_value_axis)
  end

  test "chart_builder and series_builder reject unknown keyword arguments" do
    omit "Passes unknown keywords rejected by RBS::Test runtime hooks before method validation" if defined?(RBS::Test)

    builder = Xlsxrb::ChartBuilder.new
    %i[
      title series legend plot_area chart_space data_labels view3d
      category_axis value_axis secondary_value_axis data_table series_axis
    ].each do |method_name|
      err = assert_raise(ArgumentError, "ChartBuilder##{method_name}") do
        builder.public_send(method_name, __unknown_opt__: true)
      end
      assert_match(/unknown keyword: :__unknown_opt__/, err.message)
    end

    series_builder = Xlsxrb::ChartBuilder::SeriesBuilder.new
    %i[marker fill line trendline data_labels].each do |method_name|
      err = assert_raise(ArgumentError, "SeriesBuilder##{method_name}") do
        series_builder.public_send(method_name, __unknown_opt__: true)
      end
      assert_match(/unknown keyword: :__unknown_opt__/, err.message)
    end
  end

  test "first_slice_angle and deprecated first_slice_ang" do
    builder = Xlsxrb::ChartBuilder.new
    assert_nil(builder.first_slice_angle)
    builder.first_slice_angle = 90
    assert_equal(90, builder.first_slice_angle)
    assert_equal(90, builder.options[:first_slice_ang])

    captured = capture_warnings do
      builder.first_slice_ang = 45
      assert_equal(45, builder.first_slice_ang)
    end
    assert_include(captured, "ChartBuilder#first_slice_ang= is deprecated")
    assert_include(captured, "ChartBuilder#first_slice_ang is deprecated")
  end

  test "chart_builder series preserves keyword arguments when block is also given" do
    builder = Xlsxrb::ChartBuilder.new
    builder.series(name: "Revenue", axis: :secondary) do |s|
      s.categories = "Sheet1!$A$2:$A$5"
      s.values = "Sheet1!$B$2:$B$5"
    end

    assert_equal(1, builder.series.size)
    s0 = builder.series.first
    assert_equal("Revenue", s0[:name])
    assert_equal(:secondary, s0[:axis])
    assert_equal(true, s0[:secondary_axis])
    assert_equal("Sheet1!$A$2:$A$5", s0[:categories])
    assert_equal("Sheet1!$B$2:$B$5", s0[:values])
  end

  test "chart_builder and series_builder hash setters reject unknown keys" do
    builder = Xlsxrb::ChartBuilder.new
    builder.title = { text: "Ok" }
    assert_equal({ text: "Ok" }, builder.title)
    builder.series = [{ name: "Ok", values: "A1:A2" }]
    assert_equal([{ name: "Ok", values: "A1:A2" }], builder.series)

    %i[
      title= legend= plot_area= chart_space= data_labels= data_table= view3d=
      category_axis= value_axis= secondary_value_axis= series_axis=
    ].each do |setter|
      err = assert_raise(ArgumentError, "ChartBuilder##{setter}") do
        builder.public_send(setter, { __unknown_opt__: true })
      end
      assert_match(/unknown keyword: :__unknown_opt__/, err.message)
    end

    assert_match(
      /unknown keyword: :__unknown_opt__/,
      assert_raise(ArgumentError) { builder.series = [{ name: "S1", __unknown_opt__: true }] }.message
    )

    series_builder = Xlsxrb::ChartBuilder::SeriesBuilder.new
    %i[marker= fill= line= trendline= data_labels=].each do |setter|
      err = assert_raise(ArgumentError, "SeriesBuilder##{setter}") do
        series_builder.public_send(setter, { __unknown_opt__: true })
      end
      assert_match(/unknown keyword: :__unknown_opt__/, err.message)
    end
  end

  test "chart_builder rejects legacy series and axis keys and round-trips canonical keys" do
    builder = Xlsxrb::ChartBuilder.new
    assert_match(/:categories/, assert_raise(ArgumentError) { builder.series(cat_ref: "S!$A$1:$A$2") }.message)
    assert_match(/:values/, assert_raise(ArgumentError) { builder.series(val_ref: "S!$B$1:$B$2") }.message)
    assert_match(/:categories/, assert_raise(ArgumentError) { builder.series = [{ cat_ref: "S!$A$1:$A$2" }] }.message)
    assert_match(/:position/, assert_raise(ArgumentError) { builder.category_axis(pos: :bottom) }.message)
    assert_match(/:position/, assert_raise(ArgumentError) { builder.category_axis = { pos: :bottom } }.message)
    assert_match(/:position/, assert_raise(ArgumentError) { builder.value_axis(pos: :left) }.message)
    assert_match(/:position/, assert_raise(ArgumentError) { builder.secondary_value_axis(pos: :right) }.message)
    assert_match(/:position/, assert_raise(ArgumentError) { builder.series_axis(pos: :bottom) }.message)

    wb = Xlsxrb.build do |w|
      w.sheet("S") do |s|
        s.row(%w[Cat Val])
        s.row(["A", 10])
        s.chart(:bar) do |c|
          c.series(categories: "S!$A$2:$A$2", values: "S!$B$2:$B$2")
          c.category_axis = { position: :bottom }
          c.value_axis = { position: :left }
        end
      end
    end

    built_chart = wb.sheet("S").charts.first
    built_ser = built_chart.series.first
    assert_equal("S!$A$2:$A$2", built_ser[:categories])
    assert_equal("S!$B$2:$B$2", built_ser[:values])
    assert_false(built_ser.key?(:cat_ref))
    assert_false(built_ser.key?(:val_ref))
    assert_equal(:bottom, built_chart.category_axis[:position])
    assert_equal(:left, built_chart.value_axis[:position])
    assert_false(built_chart.category_axis.key?(:pos))
    assert_false(built_chart.value_axis.key?(:pos))

    loaded_chart = Xlsxrb.load(StringIO.new(Xlsxrb.write(wb))).sheet("S").charts.first
    loaded_ser = loaded_chart.series.first
    assert_equal("S!$A$2:$A$2", loaded_ser[:categories])
    assert_equal("S!$B$2:$B$2", loaded_ser[:values])
    assert_false(loaded_ser.key?(:cat_ref))
    assert_false(loaded_ser.key?(:val_ref))
    assert_equal(:bottom, loaded_chart.category_axis[:position])
    assert_equal(:left, loaded_chart.value_axis[:position])
    assert_false(loaded_chart.category_axis.key?(:pos))
    assert_false(loaded_chart.value_axis.key?(:pos))
  end
end
