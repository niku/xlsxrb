# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Builder for block-style chart definitions.
  #
  # @example Create a chart definition
  #   builder = ChartBuilder.new
  #   builder.type = :column
  #   builder.title = "Quarterly Sales"
  #   builder.series do |s|
  #     s.name = "2026"
  #     s.categories = "Sheet1!$A$2:$A$5"
  #     s.values = "Sheet1!$B$2:$B$5"
  #   end
  #
  # @api public
  class ChartBuilder
    TITLE_KEYS = %i[text font line fill fill_color no_fill line_color line_width line_dash no_line rotation layout overlay].freeze
    SERIES_KEYS = %i[
      name categories cat_ref_type values bubble_size_ref type chart_type grouping axis secondary_axis order
      fill fill_color no_fill line line_color no_line line_width line_cap line_join line_miter_limit line_dash
      marker marker_symbol marker_size marker_fill marker_no_fill marker_line_color marker_line_width marker_line_dash marker_no_line
      smooth shape invert_if_negative explosion data_points data_labels trendline trendlines error_bars error_bars_list
    ].freeze
    SERIES_KEY_ALIASES = { cat_ref: :categories, val_ref: :values }.freeze
    AXIS_KEY_ALIASES = { pos: :position }.freeze
    LEGEND_KEYS = %i[position overlay entries layout line fill fill_color no_fill line_color line_width line_dash no_line font].freeze
    PLOT_AREA_KEYS = %i[line fill fill_color no_fill line_color line_width line_dash no_line layout].freeze
    CHART_SPACE_KEYS = %i[line fill fill_color no_fill line_color line_width line_dash no_line font rounded_corners style protection print_settings].freeze
    DATA_LABELS_KEYS = %i[
      position show_legend_key show_val show_cat_name show_ser_name show_percent show_bubble_size separator
      num_fmt font line fill fill_color no_fill line_color line_width line_dash no_line show_leader_lines leader_lines labels
    ].freeze
    VIEW3D_KEYS = %i[rot_x rot_y h_percent depth_percent r_ang_ax perspective].freeze
    CATEGORY_AXIS_KEYS = %i[
      title num_fmt position major_gridlines minor_gridlines font line line_color line_width line_dash no_line fill no_fill
      min max label_rotation rotation orientation delete major_tick_mark minor_tick_mark tick_lbl_pos
      crosses crosses_at auto lbl_algn lbl_offset tick_lbl_skip tick_mark_skip no_multi_lvl_lbl
      log_base type base_time_unit major_time_unit minor_time_unit major_unit minor_unit
    ].freeze
    VALUE_AXIS_KEYS = %i[
      title num_fmt position major_gridlines minor_gridlines font line line_color line_width line_dash no_line fill no_fill
      min max major_unit minor_unit label_rotation rotation crosses crosses_at cross_between delete orientation
      log_base disp_units major_tick_mark minor_tick_mark tick_lbl_pos
    ].freeze
    DATA_TABLE_KEYS = %i[show_horz_border show_vert_border show_outline show_keys line fill fill_color no_fill line_color line_width line_dash no_line font].freeze
    SERIES_AXIS_KEYS = %i[orientation delete position major_tick_mark minor_tick_mark tick_lbl_pos tick_lbl_skip tick_mark_skip].freeze

    private_constant :TITLE_KEYS, :SERIES_KEYS, :SERIES_KEY_ALIASES, :AXIS_KEY_ALIASES, :LEGEND_KEYS,
                     :PLOT_AREA_KEYS, :CHART_SPACE_KEYS, :DATA_LABELS_KEYS, :VIEW3D_KEYS,
                     :CATEGORY_AXIS_KEYS, :VALUE_AXIS_KEYS, :DATA_TABLE_KEYS, :SERIES_AXIS_KEYS

    # @return [Hash{Symbol => Object}] The configured chart options.
    #: () -> void
    def initialize
      @options = {}
    end

    # @return [Hash{Symbol => Object}]
    # @api private
    attr_reader :options #: Hash[Symbol, untyped]

    # Gets the chart type (e.g. :line, :bar, :pie, :area, :radar, :scatter).
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def type
      @options[:type]
    end

    # Sets the chart type.
    #
    # @param value [Symbol, nil]
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? value) -> Symbol?
    def type=(value)
      @options[:type] = Elements::Enums.normalize_input!(:chart_type, value, name: :type)
    end

    # Gets or configures the chart title.
    #
    # @overload title
    #   Returns the configured title options or text.
    #   @return [String, Hash{Symbol => Object}, nil]
    # @overload title(**kwargs)
    #   Configures title using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> (String | Hash[Symbol, untyped] | nil)
    def title(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:title])
      else
        validated = DslHelpers.checked_chart_part(:title, DslHelpers.validate_allowed_keywords(kwargs, allowed: TITLE_KEYS, context: "ChartBuilder#title", changes: DslHelpers::CHART_TITLE_KEYWORDS), "ChartBuilder#title", [:title])
        DslHelpers.validate_chart_layout!(validated[:layout]) if validated.key?(:layout)
        @options[:title] = DslHelpers.normalize_drawing_box_colors!(validated, "chart title")
        nil
      end
    end

    # Sets the chart title.
    #
    # @param value [String, Hash{Symbol => Object}, nil]
    # @return [String, Hash{Symbol => Object}, nil]
    # @api public
    #: (String | Hash[Symbol, untyped] | nil value) -> (String | Hash[Symbol, untyped] | nil)
    def title=(value)
      if value.is_a?(Hash)
        validated = DslHelpers.checked_chart_part(:title, DslHelpers.validate_allowed_keywords(value, allowed: TITLE_KEYS, context: "ChartBuilder#title=", changes: DslHelpers::CHART_TITLE_KEYWORDS), "ChartBuilder#title=", [:title])
        DslHelpers.validate_chart_layout!(validated[:layout]) if validated.key?(:layout)
        @options[:title] = DslHelpers.normalize_drawing_box_colors!(validated, "chart title")
      else
        @options[:title] = value
      end
    end

    # Adds a data series to the chart or returns the configured series list.
    #
    # @overload series
    #   Returns the configured series options list.
    #   @return [Array<Hash{Symbol => Object}>]
    # @overload series(**kwargs)
    #   Adds a series configured via keyword arguments.
    #   @return [void]
    # @overload series(**kwargs, &block)
    #   Initializes a series with keyword arguments and yields its builder for further configuration.
    #   @yield [series_builder]
    #   @yieldparam series_builder [SeriesBuilder]
    #   @return [void]
    # @api public
    #: (**untyped kwargs) ?{ (SeriesBuilder) -> void } -> (Array[Hash[Symbol, untyped]] | nil)
    def series(**kwargs, &)
      if block_given?
        validated = kwargs.empty? ? {} : validate_series_options(DslHelpers.validate_allowed_keywords(kwargs, allowed: SERIES_KEYS, context: "ChartBuilder#series", aliases: SERIES_KEY_ALIASES, changes: DslHelpers::CHART_SERIES_KEYWORDS), "ChartBuilder#series")
        sb = SeriesBuilder.new(**validated)
        yield sb
        (@options[:series] ||= []) << sb.options
        nil
      elsif !kwargs.empty?
        (@options[:series] ||= []) << validate_series_options(DslHelpers.validate_allowed_keywords(kwargs, allowed: SERIES_KEYS, context: "ChartBuilder#series", aliases: SERIES_KEY_ALIASES, changes: DslHelpers::CHART_SERIES_KEYWORDS), "ChartBuilder#series")
        nil
      else
        Elements.frozen_value(@options[:series] || [])
      end
    end

    # Sets series array.
    #
    # @param value [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}]
    # @return [Array<Hash{Symbol => Object}>]
    # @api public
    #: (Array[Hash[Symbol, untyped]] | Hash[Symbol, untyped] value) -> (Array[Hash[Symbol, untyped]] | Hash[Symbol, untyped])
    def series=(value)
      items = value.is_a?(Hash) ? [value] : value || []
      DslHelpers.reject_value("chart series", "a Hash, or an Array of them for more than one series", value) unless items.is_a?(Array) && items.all?(Hash)
      @options[:series] = items.map do |item|
        validate_series_options(DslHelpers.validate_allowed_keywords(item, allowed: SERIES_KEYS, context: "ChartBuilder#series=", aliases: SERIES_KEY_ALIASES, changes: DslHelpers::CHART_SERIES_KEYWORDS), "ChartBuilder#series=")
      end
    end

    # Gets or configures the legend property for this chart.
    #
    # @overload legend
    #   Returns the configured legend property.
    #   @return [Object]
    # @overload legend(**kwargs)
    #   Configures legend using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def legend(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:legend])
      else
        @options[:legend] = legend_options(kwargs, "ChartBuilder#legend")
        nil
      end
    end

    # Sets the legend property. `false` writes the chart without a legend, which it has otherwise.
    #
    # @param value [Hash{Symbol => Object}, Elements::ChartLegend, false, nil]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def legend=(value)
      @options[:legend] = value.is_a?(Hash) ? legend_options(value, "ChartBuilder#legend=") : value
    end

    # Gets or configures the plot_area property for this chart.
    #
    # @overload plot_area
    #   Returns the configured plot_area property.
    #   @return [Object]
    # @overload plot_area(**kwargs)
    #   Configures plot_area using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def plot_area(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:plot_area])
      else
        validated = DslHelpers.checked_chart_part(:plot_area, DslHelpers.validate_allowed_keywords(kwargs, allowed: PLOT_AREA_KEYS, context: "ChartBuilder#plot_area", changes: DslHelpers::CHART_PLOT_AREA_KEYWORDS), "ChartBuilder#plot_area", [:plot_area])
        DslHelpers.validate_chart_layout!(validated[:layout]) if validated.key?(:layout)
        @options[:plot_area] = DslHelpers.normalize_drawing_box_colors!(validated, "chart plot_area")
        nil
      end
    end

    # Sets the plot_area property.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def plot_area=(value)
      if value.is_a?(Hash)
        validated = DslHelpers.checked_chart_part(:plot_area, DslHelpers.validate_allowed_keywords(value, allowed: PLOT_AREA_KEYS, context: "ChartBuilder#plot_area=", changes: DslHelpers::CHART_PLOT_AREA_KEYWORDS), "ChartBuilder#plot_area=", [:plot_area])
        DslHelpers.validate_chart_layout!(validated[:layout]) if validated.key?(:layout)
        @options[:plot_area] = DslHelpers.normalize_drawing_box_colors!(validated, "chart plot_area")
      else
        @options[:plot_area] = value
      end
    end

    # Gets or configures the chart_space property for this chart.
    #
    # @overload chart_space
    #   Returns the configured chart_space property.
    #   @return [Object]
    # @overload chart_space(**kwargs)
    #   Configures chart_space using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def chart_space(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:chart_space])
      else
        validated = DslHelpers.checked_chart_part(:chart_space, DslHelpers.validate_allowed_keywords(kwargs, allowed: CHART_SPACE_KEYS, context: "ChartBuilder#chart_space", changes: DslHelpers::CHART_SPACE_KEYWORDS), "ChartBuilder#chart_space", [:chart_space])
        DslHelpers.validate_enum_fields!(validated[:print_settings][:page_setup], { orientation: :orientation }) if validated[:print_settings].is_a?(Hash) && validated[:print_settings][:page_setup].is_a?(Hash)
        @options[:chart_space] = DslHelpers.normalize_drawing_box_colors!(validated, "chart chart_space")
        nil
      end
    end

    # Sets the chart_space property.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def chart_space=(value)
      if value.is_a?(Hash)
        validated = DslHelpers.checked_chart_part(:chart_space, DslHelpers.validate_allowed_keywords(value, allowed: CHART_SPACE_KEYS, context: "ChartBuilder#chart_space=", changes: DslHelpers::CHART_SPACE_KEYWORDS), "ChartBuilder#chart_space=", [:chart_space])
        DslHelpers.validate_enum_fields!(validated[:print_settings][:page_setup], { orientation: :orientation }) if validated[:print_settings].is_a?(Hash) && validated[:print_settings][:page_setup].is_a?(Hash)
        @options[:chart_space] = DslHelpers.normalize_drawing_box_colors!(validated, "chart chart_space")
      else
        @options[:chart_space] = value
      end
    end

    # Gets the style index/id for this chart.
    #
    # @return [Integer, String, Hash, nil] The configured style property.
    # @api public
    #: () -> untyped
    def style
      Elements.frozen_value(@options[:style])
    end

    # Sets the style property.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def style=(value)
      @options[:style] = value
    end

    # Gets or configures data labels for this chart.
    #
    # @overload data_labels
    #   Returns the configured data_labels property.
    #   @return [Object]
    # @overload data_labels(**kwargs)
    #   Configures data_labels using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def data_labels(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:data_labels])
      else
        @options[:data_labels] = DslHelpers.validate_chart_data_labels!(DslHelpers.checked_chart_part(:data_labels, DslHelpers.validate_allowed_keywords(kwargs, allowed: DATA_LABELS_KEYS, context: "ChartBuilder#data_labels", changes: DslHelpers::CHART_DATA_LABELS_KEYWORDS), "ChartBuilder#data_labels", [:data_labels]))
        nil
      end
    end

    # Sets data labels.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def data_labels=(value)
      @options[:data_labels] = value.is_a?(Hash) ? DslHelpers.validate_chart_data_labels!(DslHelpers.checked_chart_part(:data_labels, DslHelpers.validate_allowed_keywords(value, allowed: DATA_LABELS_KEYS, context: "ChartBuilder#data_labels=", changes: DslHelpers::CHART_DATA_LABELS_KEYWORDS), "ChartBuilder#data_labels=", [:data_labels])) : value
    end

    # Returns whether to plot visible cells only.
    #
    # @return [Boolean]
    # @api public
    #: () -> bool
    def plot_visible_only?
      @options[:plot_visible_only] ? true : false
    end

    # Sets whether to plot visible cells only.
    #
    # @param value [Boolean, nil]
    # @return [Boolean, nil]
    # @api public
    #: (bool? value) -> bool?
    def plot_visible_only=(value)
      @options[:plot_visible_only] = value
    end

    # Gets how blank cells are displayed in the chart.
    #
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def display_blanks_as
      @options[:display_blanks_as]
    end

    # Sets display blanks as mode.
    #
    # @param value [Symbol, nil]
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? value) -> Symbol?
    def display_blanks_as=(value)
      @options[:display_blanks_as] = Elements::Enums.normalize_input!(:chart_display_blanks_as, value, name: :display_blanks_as)
    end

    # Gets or configures 3D view properties for 3D charts.
    #
    # @overload view_3d
    #   Returns the configured view_3d property.
    #   @return [Object]
    # @overload view_3d(**kwargs)
    #   Configures view_3d using keyword arguments (`rotation_x:`, `rotation_y:`, `height_percent:`,
    #   `depth_percent:`, `right_angle_axes:`, `perspective:`).
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def view_3d(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:view_3d])
      else
        @options[:view_3d] = DslHelpers.checked_chart_part(:view_3d, DslHelpers.validate_allowed_keywords(kwargs, allowed: VIEW3D_KEYS, context: "ChartBuilder#view_3d", changes: DslHelpers::CHART_VIEW3D_KEYWORDS), "ChartBuilder#view_3d", [:view_3d])
        nil
      end
    end

    # Sets 3D view properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def view_3d=(value)
      @options[:view_3d] = value.is_a?(Hash) ? DslHelpers.checked_chart_part(:view_3d, DslHelpers.validate_allowed_keywords(value, allowed: VIEW3D_KEYS, context: "ChartBuilder#view_3d=", changes: DslHelpers::CHART_VIEW3D_KEYWORDS), "ChartBuilder#view_3d=", [:view_3d]) : value
    end

    # Gets or configures 3D view properties for 3D charts.
    #
    # @overload view3d
    #   Returns the configured view3d property.
    #   @return [Object]
    # @overload view3d(**kwargs)
    #   Configures view3d using keyword arguments.
    #   @return [void]
    # @deprecated Removed in 0.4.0. Use {#view_3d}.
    # @api public
    #: (**untyped kwargs) -> untyped
    def view3d(**kwargs)
      Deprecation.warn("ChartBuilder#view3d is deprecated and will be removed in 0.4.0; use view_3d.")
      if kwargs.empty?
        Elements.frozen_value(@options[:view3d])
      else
        @options[:view3d] = DslHelpers.checked_chart_part(:view_3d, DslHelpers.validate_allowed_keywords(kwargs, allowed: VIEW3D_KEYS, context: "ChartBuilder#view3d", changes: DslHelpers::CHART_VIEW3D_KEYWORDS), "ChartBuilder#view3d", [:view_3d])
        nil
      end
    end

    # Sets 3D view properties.
    #
    # @param value [Object]
    # @return [Object]
    # @deprecated Removed in 0.4.0. Use {#view_3d=}.
    # @api public
    #: (untyped value) -> untyped
    def view3d=(value)
      Deprecation.warn("ChartBuilder#view3d= is deprecated and will be removed in 0.4.0; use view_3d=.")
      @options[:view3d] = value.is_a?(Hash) ? DslHelpers.checked_chart_part(:view_3d, DslHelpers.validate_allowed_keywords(value, allowed: VIEW3D_KEYS, context: "ChartBuilder#view3d=", changes: DslHelpers::CHART_VIEW3D_KEYWORDS), "ChartBuilder#view3d=", [:view_3d]) : value
    end

    # Gets or configures the category axis properties for this chart.
    #
    # @overload category_axis
    #   Returns the configured category axis property.
    #   @return [Object]
    # @overload category_axis(**kwargs)
    #   Configures category axis using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def category_axis(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:category_axis])
      else
        @options[:category_axis] = axis_options(:category_axis, CATEGORY_AXIS_KEYS, "ChartBuilder#category_axis", kwargs)
        nil
      end
    end

    # Sets category axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def category_axis=(value)
      @options[:category_axis] = value.is_a?(Hash) ? axis_options(:category_axis, CATEGORY_AXIS_KEYS, "ChartBuilder#category_axis=", value) : value
    end

    # Gets or configures the value axis properties for this chart.
    #
    # @overload value_axis
    #   Returns the configured value axis property.
    #   @return [Object]
    # @overload value_axis(**kwargs)
    #   Configures value axis using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def value_axis(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:value_axis])
      else
        @options[:value_axis] = axis_options(:value_axis, VALUE_AXIS_KEYS, "ChartBuilder#value_axis", kwargs)
        nil
      end
    end

    # Sets value axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def value_axis=(value)
      @options[:value_axis] = value.is_a?(Hash) ? axis_options(:value_axis, VALUE_AXIS_KEYS, "ChartBuilder#value_axis=", value) : value
    end

    # Gets or configures the secondary value axis properties for combo charts.
    #
    # @overload secondary_value_axis
    #   Returns the configured secondary value axis property.
    #   @return [Object]
    # @overload secondary_value_axis(**kwargs)
    #   Configures secondary value axis using keyword arguments.
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def secondary_value_axis(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:secondary_value_axis])
      else
        @options[:secondary_value_axis] = axis_options(:secondary_value_axis, VALUE_AXIS_KEYS, "ChartBuilder#secondary_value_axis", kwargs)
        nil
      end
    end

    # Sets secondary value axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def secondary_value_axis=(value)
      @options[:secondary_value_axis] = value.is_a?(Hash) ? axis_options(:secondary_value_axis, VALUE_AXIS_KEYS, "ChartBuilder#secondary_value_axis=", value) : value
    end

    # Gets or configures the chart data table (`<c:dTable>`).
    #
    # @overload data_table
    #   Returns the configured data table options.
    #   @return [Object]
    # @overload data_table(**kwargs)
    #   Configures data table options (e.g. `show_horizontal_border:`, `show_vertical_border:`,
    #   `show_outline:`, `show_keys:`).
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def data_table(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:data_table])
      else
        @options[:data_table] = DslHelpers.checked_chart_part(:data_table, DslHelpers.validate_allowed_keywords(kwargs, allowed: DATA_TABLE_KEYS, context: "ChartBuilder#data_table", changes: DslHelpers::CHART_DATA_TABLE_KEYWORDS), "ChartBuilder#data_table", [:data_table])
        nil
      end
    end

    # Sets the chart data table configuration (`<c:dTable>`).
    # Passing `true` enables horizontal/vertical borders, outline, and legend keys.
    #
    # @param value [Boolean, Hash, nil]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def data_table=(value)
      if value == true
        @options[:data_table] = { show_horz_border: true, show_vert_border: true, show_outline: true, show_keys: true }
      elsif value == false || value.nil?
        @options.delete(:data_table)
      else
        @options[:data_table] = value.is_a?(Hash) ? DslHelpers.checked_chart_part(:data_table, DslHelpers.validate_allowed_keywords(value, allowed: DATA_TABLE_KEYS, context: "ChartBuilder#data_table=", changes: DslHelpers::CHART_DATA_TABLE_KEYWORDS), "ChartBuilder#data_table=", [:data_table]) : value
      end
      value
    end

    # Gets or configures the series axis (`<c:serAx>`) properties for 3D charts.
    #
    # @overload series_axis
    #   Returns the configured series axis property.
    #   @return [Object]
    # @overload series_axis(**kwargs)
    #   Configures series axis using keyword arguments (`orientation:`, `delete:`, `position:`,
    #   `major_tick_mark:`, `minor_tick_mark:`, `tick_label_position:`, `tick_label_skip:`, `tick_mark_skip:`).
    #   @return [void]
    # @api public
    #: (**untyped kwargs) -> untyped
    def series_axis(**kwargs)
      if kwargs.empty?
        Elements.frozen_value(@options[:series_axis])
      else
        @options[:series_axis] = axis_options(:series_axis, SERIES_AXIS_KEYS, "ChartBuilder#series_axis", kwargs)
        nil
      end
    end

    # Sets series axis (`<c:serAx>`) properties for 3D charts.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def series_axis=(value)
      @options[:series_axis] = value.is_a?(Hash) ? axis_options(:series_axis, SERIES_AXIS_KEYS, "ChartBuilder#series_axis=", value) : value
    end

    # Returns the gap width percentage between bar/column clusters (`<c:gapWidth>`), or nil.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def gap_width
      @options[:gap_width]
    end

    # Sets the gap width percentage between bar/column clusters (`<c:gapWidth>`).
    #
    # @param value [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Integer? value) -> Integer?
    def gap_width=(value)
      @options[:gap_width] = value
    end

    # Returns the doughnut hole size percentage (`<c:holeSize>`), or nil.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def hole_size
      @options[:hole_size]
    end

    # Sets the doughnut hole size percentage (`<c:holeSize>`, 10..90).
    #
    # @param value [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Integer? value) -> Integer?
    def hole_size=(value)
      @options[:hole_size] = value
    end

    # Returns the angle of the first pie/doughnut slice in degrees (`<c:firstSliceAng>`), or nil.
    #
    # @return [Integer, nil]
    # @api public
    #: () -> Integer?
    def first_slice_angle
      @options[:first_slice_ang]
    end

    # Sets the angle of the first pie/doughnut slice in degrees (`<c:firstSliceAng>`, 0..360).
    #
    # @param value [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Integer? value) -> Integer?
    def first_slice_angle=(value)
      @options[:first_slice_ang] = value
    end

    # Returns whether to show the legend key in data labels.
    #
    # @return [Boolean]
    # @deprecated Removed in 0.4.0. Read +show_legend_key+ of {#data_labels}.
    # @api public
    #: () -> bool
    def show_legend_key?
      Deprecation.warn("ChartBuilder#show_legend_key? is deprecated and will be removed in 0.4.0; read show_legend_key of data_labels.")
      @options[:show_legend_key] ? true : false
    end

    # Sets whether to show the legend key in data labels. The value is written only when
    # {#data_labels} is given as keywords too.
    #
    # @param value [Boolean, nil]
    # @return [Boolean, nil]
    # @deprecated Removed in 0.4.0. Use +data_labels(show_legend_key: value)+.
    # @api public
    #: (bool? value) -> bool?
    def show_legend_key=(value)
      Deprecation.warn("ChartBuilder#show_legend_key= is deprecated and will be removed in 0.4.0; use data_labels(show_legend_key: value).")
      @options[:show_legend_key] = value
    end

    # @api private
    #: (Hash[Symbol, untyped] opts, String setter) -> Hash[Symbol, untyped]
    def validate_series_options(opts, setter)
      DslHelpers.validate_chart_series!(DslHelpers.checked_chart_part(:series, opts, setter, [:series]))
      DslHelpers.normalize_chart_series_colors!(opts)
    end
    private :validate_series_options

    # Returns the keywords of the legend under the names the 0.3 series stores, checked.
    #
    # @api private
    #: (Hash[untyped, untyped] value, String setter) -> Hash[Symbol, untyped]
    def legend_options(value, setter)
      validated = DslHelpers.validate_allowed_keywords(value, allowed: LEGEND_KEYS, context: setter, aliases: AXIS_KEY_ALIASES, changes: DslHelpers::CHART_LEGEND_KEYWORDS)
      legend = DslHelpers.checked_chart_part(:legend, validated, setter, [:legend])
      DslHelpers.validate_chart_legend!(DslHelpers.chart_part_drawing(:legend, legend, [:legend]))
      DslHelpers.normalize_drawing_box_colors!(legend, "chart legend")
    end
    private :legend_options

    AXIS_KINDS = { category_axis: :category_axis, value_axis: :value_axis, secondary_value_axis: :value_axis, series_axis: :series_axis }.freeze
    private_constant :AXIS_KINDS

    # Returns the keywords of an axis under the names the 0.3 series stores, checked.
    #
    # @api private
    #: (Symbol name, Array[Symbol] allowed, String context, Hash[untyped, untyped] value) -> Hash[Symbol, untyped]
    def axis_options(name, allowed, context, value)
      validated = DslHelpers.validate_allowed_keywords(value, allowed: allowed, context: context, aliases: AXIS_KEY_ALIASES, changes: DslHelpers::CHART_AXIS_KEYWORDS)
      DslHelpers.validate_chart_axis!(DslHelpers.checked_chart_part(AXIS_KINDS.fetch(name), validated, context, [name]))
      DslHelpers.normalize_drawing_box_colors!(validated, "chart #{name}")
    end
    private :axis_options

    # Builder for a single series entry in block-style chart definitions.
    #
    # @api public
    class SeriesBuilder
      MARKER_KEYS = %i[symbol size line fill fill_color no_fill line_color line_width line_dash no_line].freeze
      FILL_KEYS = %i[none color gradient pattern fill_color no_fill].freeze
      LINE_KEYS = %i[
        none color width dash custom_dash cap compound alignment join miter_limit head_end tail_end
        no_line line_color line_width line_dash line_cap line_join line_miter_limit
      ].freeze
      TRENDLINE_KEYS = %i[name type order period forward backward intercept disp_r_sqr disp_eq line line_color line_width line_dash no_line label].freeze
      DATA_LABELS_KEYS = %i[
        position show_legend_key show_val show_cat_name show_ser_name show_percent show_bubble_size separator
        num_fmt font line fill fill_color no_fill line_color line_width line_dash no_line show_leader_lines leader_lines labels
      ].freeze

      private_constant :MARKER_KEYS, :FILL_KEYS, :LINE_KEYS, :TRENDLINE_KEYS, :DATA_LABELS_KEYS

      # Creates a new builder for a chart series definition.
      #: (**untyped kwargs) -> void
      def initialize(**kwargs)
        @options = if kwargs.empty?
                     {}
                   else
                     DslHelpers.validate_chart_series!(
                       DslHelpers.validate_allowed_keywords(kwargs, allowed: SERIES_KEYS, context: "ChartBuilder::SeriesBuilder#initialize")
                     )
                   end
        @options[:secondary_axis] = (@options[:axis].to_s == "secondary") if @options.key?(:axis) && !@options.key?(:secondary_axis)
      end

      # @return [Hash{Symbol => Object}]
      # @api private
      attr_reader :options #: Hash[Symbol, untyped]

      # Gets categories reference for this series (e.g. "Sheet1!$A$2:$A$10").
      #
      # @return [Object]
      # @api public
      #: () -> untyped
      def categories
        Elements.frozen_value(@options[:categories])
      end

      # Sets categories reference for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def categories=(value)
        @options[:categories] = value
      end

      # Gets values reference for this series (e.g. "Sheet1!$B$2:$B$10").
      #
      # @return [Object]
      # @api public
      #: () -> untyped
      def values
        Elements.frozen_value(@options[:values])
      end

      # Sets values reference for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def values=(value)
        @options[:values] = value
      end

      # Gets the name for this series: a text ("Total Sales"), or a reference to the cell that holds it
      # ("Sheet1!$B$1"). A cell without its sheet ("B1") is a text.
      #
      # @return [Object]
      # @api public
      #: () -> untyped
      def name
        Elements.frozen_value(@options[:name])
      end

      # Sets name for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def name=(value)
        @options[:name] = value
      end

      # Gets or configures data markers for this series.
      #
      # @overload marker
      #   Returns the configured marker property.
      #   @return [Object]
      # @overload marker(**kwargs)
      #   Configures the marker as +marker:+ of a series takes it: +symbol:+, +size:+, +line:+,
      #   and +fill:+.
      #   @return [void]
      # @api public
      #: (**untyped kwargs) -> untyped
      def marker(**kwargs)
        if kwargs.empty?
          Elements.frozen_value(@options[:marker])
        else
          @options[:marker] = drawing_option(:marker, kwargs, MARKER_KEYS, "ChartBuilder::SeriesBuilder#marker")
          nil
        end
      end

      # Sets marker for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def marker=(value)
        @options[:marker] = drawing_option(:marker, value, MARKER_KEYS, "ChartBuilder::SeriesBuilder#marker=")
      end

      # Gets or configures the fill of this series.
      #
      # @overload fill
      #   Returns the configured fill property.
      #   @return [Object]
      # @overload fill(**kwargs)
      #   Configures the fill as +fill:+ of a series takes it: +color:+, or +none: true+.
      #   @return [void]
      # @api public
      #: (**untyped kwargs) -> untyped
      def fill(**kwargs)
        if kwargs.empty?
          Elements.frozen_value(@options[:fill])
        else
          @options[:fill] = drawing_option(:fill, kwargs, FILL_KEYS, "ChartBuilder::SeriesBuilder#fill")
          nil
        end
      end

      # Sets fill for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def fill=(value)
        @options[:fill] = drawing_option(:fill, value, FILL_KEYS, "ChartBuilder::SeriesBuilder#fill=")
      end

      # Gets or configures the line of this series.
      #
      # @overload line
      #   Returns the configured line property.
      #   @return [Object]
      # @overload line(**kwargs)
      #   Configures the line as +line:+ of a series takes it: +color:+, +width:+ in points,
      #   +dash:+, +cap:+, +join:+, and +miter_limit:+ in percent, or +none: true+.
      #   @return [void]
      # @api public
      #: (**untyped kwargs) -> untyped
      def line(**kwargs)
        if kwargs.empty?
          Elements.frozen_value(@options[:line])
        else
          @options[:line] = drawing_option(:line, kwargs, LINE_KEYS, "ChartBuilder::SeriesBuilder#line")
          nil
        end
      end

      # Sets line for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def line=(value)
        @options[:line] = drawing_option(:line, value, LINE_KEYS, "ChartBuilder::SeriesBuilder#line=")
      end

      # Gets the trendlines of this series.
      #
      # @return [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @api public
      #: () -> untyped
      def trendlines
        Elements.frozen_value(@options[:trendlines])
      end

      # Sets the trendlines of this series, as +trendlines:+ of a series takes them.
      #
      # @param value [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @return [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @api public
      #: (untyped value) -> untyped
      def trendlines=(value)
        hold(:trendlines, value, "trendlines=")
      end

      # Gets the error bars of this series.
      #
      # @return [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @api public
      #: () -> untyped
      def error_bars
        Elements.frozen_value(@options[:error_bars])
      end

      # Sets the error bars of this series, as +error_bars:+ of a series takes them.
      #
      # @param value [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @return [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}, nil]
      # @api public
      #: (untyped value) -> untyped
      def error_bars=(value)
        hold(:error_bars, value, "error_bars=")
      end

      # Gets the points of this series that are drawn in their own way.
      #
      # @return [Array<Hash{Symbol => Object}>, nil]
      # @api public
      #: () -> untyped
      def data_points
        Elements.frozen_value(@options[:data_points])
      end

      # Sets the points of this series that are drawn in their own way, as +data_points:+ of a series
      # takes them.
      #
      # @param value [Array<Hash{Symbol => Object}>, nil]
      # @return [Array<Hash{Symbol => Object}>, nil]
      # @api public
      #: (untyped value) -> untyped
      def data_points=(value)
        hold(:data_points, value, "data_points=")
      end

      # Gets or configures trendline for this series.
      #
      # @overload trendline
      #   Returns the configured trendline property.
      #   @return [Object]
      # @overload trendline(**kwargs)
      #   Configures trendline using keyword arguments.
      #   @return [void]
      # @deprecated Removed in 0.4.0. Use {#trendlines}.
      # @api public
      #: (**untyped kwargs) -> untyped
      def trendline(**kwargs)
        Deprecation.warn("ChartBuilder::SeriesBuilder#trendline is deprecated and will be removed in 0.4.0; use trendlines.")
        if kwargs.empty?
          Elements.frozen_value(@options[:trendline])
        else
          @options[:trendline] = DslHelpers.validate_chart_trendline!(DslHelpers.checked_chart_part(:trendline, DslHelpers.validate_allowed_keywords(kwargs, allowed: TRENDLINE_KEYS, context: "ChartBuilder::SeriesBuilder#trendline", changes: DslHelpers::CHART_TRENDLINE_KEYWORDS), "ChartBuilder::SeriesBuilder#trendline", %i[series trendline]))
          nil
        end
      end

      # Sets trendline for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @deprecated Removed in 0.4.0. Use {#trendlines=}.
      # @api public
      #: (untyped value) -> untyped
      def trendline=(value)
        Deprecation.warn("ChartBuilder::SeriesBuilder#trendline= is deprecated and will be removed in 0.4.0; use trendlines=.")
        @options[:trendline] = value.is_a?(Hash) ? DslHelpers.validate_chart_trendline!(DslHelpers.checked_chart_part(:trendline, DslHelpers.validate_allowed_keywords(value, allowed: TRENDLINE_KEYS, context: "ChartBuilder::SeriesBuilder#trendline=", changes: DslHelpers::CHART_TRENDLINE_KEYWORDS), "ChartBuilder::SeriesBuilder#trendline=", %i[series trendline])) : value
      end

      # Gets or configures data labels for this series.
      #
      # @overload data_labels
      #   Returns the configured data_labels property.
      #   @return [Object]
      # @overload data_labels(**kwargs)
      #   Configures data_labels using keyword arguments.
      #   @return [void]
      # @api public
      #: (**untyped kwargs) -> untyped
      def data_labels(**kwargs)
        if kwargs.empty?
          Elements.frozen_value(@options[:data_labels])
        else
          @options[:data_labels] = DslHelpers.validate_chart_data_labels!(DslHelpers.checked_chart_part(:data_labels, DslHelpers.validate_allowed_keywords(kwargs, allowed: DATA_LABELS_KEYS, context: "ChartBuilder::SeriesBuilder#data_labels", changes: DslHelpers::CHART_DATA_LABELS_KEYWORDS), "ChartBuilder::SeriesBuilder#data_labels", %i[series data_labels]))
          nil
        end
      end

      # Sets data labels for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def data_labels=(value)
        @options[:data_labels] = value.is_a?(Hash) ? DslHelpers.validate_chart_data_labels!(DslHelpers.checked_chart_part(:data_labels, DslHelpers.validate_allowed_keywords(value, allowed: DATA_LABELS_KEYS, context: "ChartBuilder::SeriesBuilder#data_labels=", changes: DslHelpers::CHART_DATA_LABELS_KEYWORDS), "ChartBuilder::SeriesBuilder#data_labels=", %i[series data_labels])) : value
      end

      # Returns line smoothing for this series.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def smooth?
        @options[:smooth] ? true : false
      end

      # Sets line smoothing for this series.
      #
      # @param value [Boolean, nil]
      # @return [Boolean, nil]
      # @api public
      #: (bool? value) -> bool?
      def smooth=(value)
        @options[:smooth] = value
      end

      # Gets 3D bar/column shape (e.g. :cylinder, :cone, :pyramid).
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def shape
        @options[:shape]
      end

      # Sets 3D bar/column shape for this series.
      #
      # @param value [Symbol, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Symbol? value) -> Symbol?
      def shape=(value)
        @options[:shape] = Elements::Enums.normalize_input!(:chart_bar_shape, value, name: :shape)
      end

      # Gets individual series chart type override in combo charts.
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def type
        @options[:type]
      end

      # Sets individual series chart type override.
      #
      # @param value [Symbol, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Symbol? value) -> Symbol?
      def type=(value)
        @options[:type] = Elements::Enums.normalize_input!(:chart_type, value, name: :type)
      end

      # Gets how this series is grouped, when it differs from the +grouping+ of the chart.
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def grouping
        @options[:grouping]
      end

      # Sets how this series is grouped: +:standard+, +:clustered+ (bars only), +:stacked+, or
      # +:percent_stacked+. The series of one type on one axis have one grouping, that of the first of
      # them that gives it; without it they have that of the chart.
      #
      # @param value [Symbol, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Symbol? value) -> Symbol?
      def grouping=(value)
        @options[:grouping] = Elements::Enums.normalize_input!(:chart_grouping, value, name: :grouping)
      end

      # Returns whether this series is drawn against the secondary axis.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def secondary_axis?
        @options[:secondary_axis] ? true : false
      end

      # Sets whether this series is drawn against the secondary axis.
      #
      # @param value [Boolean, nil]
      # @return [Boolean, nil]
      # @api public
      #: (bool? value) -> bool?
      def secondary_axis=(value)
        @options[:secondary_axis] = value
      end

      # Returns whether bars of a value below zero are drawn with the colors inverted.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def invert_if_negative?
        @options[:invert_if_negative] ? true : false
      end

      # Sets whether bars of a value below zero are drawn with the colors inverted.
      #
      # @param value [Boolean, nil]
      # @return [Boolean, nil]
      # @api public
      #: (bool? value) -> bool?
      def invert_if_negative=(value)
        @options[:invert_if_negative] = value
      end

      # Gets how far the slices of a pie are moved out from its center, in percent of the radius.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def explosion
        @options[:explosion]
      end

      # Sets how far the slices of a pie are moved out from its center, in percent of the radius.
      #
      # @param value [Integer, nil]
      # @return [Integer, nil]
      # @api public
      #: (Integer? value) -> Integer?
      def explosion=(value)
        @options[:explosion] = value
      end

      # Gets the reference to the cells with the sizes of the bubbles of this series.
      #
      # @return [Object]
      # @api public
      #: () -> untyped
      def bubble_sizes
        Elements.frozen_value(@options[:bubble_size_ref])
      end

      # Sets the reference to the cells with the sizes of the bubbles of this series (e.g. "Sheet1!$C$2:$C$10").
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def bubble_sizes=(value)
        @options[:bubble_size_ref] = value
      end

      # Gets the reference to the sizes of the bubbles of this series.
      #
      # @return [Object]
      # @deprecated Removed in 0.4.0. Use {#bubble_sizes}.
      # @api public
      #: () -> untyped
      def bubble_size_ref
        Deprecation.warn("ChartBuilder::SeriesBuilder#bubble_size_ref is deprecated and will be removed in 0.4.0; use bubble_sizes.")
        Elements.frozen_value(@options[:bubble_size_ref])
      end

      # Sets the reference to the sizes of the bubbles of this series.
      #
      # @param value [Object]
      # @return [Object]
      # @deprecated Removed in 0.4.0. Use {#bubble_sizes=}.
      # @api public
      #: (untyped value) -> untyped
      def bubble_size_ref=(value)
        Deprecation.warn("ChartBuilder::SeriesBuilder#bubble_size_ref= is deprecated and will be removed in 0.4.0; use bubble_sizes=.")
        @options[:bubble_size_ref] = value
      end

      # Gets what the categories of this series are read as: +:num+ for numbers, or nil for texts.
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def category_ref_type
        @options[:cat_ref_type]
      end

      # Sets what the categories of this series are read as, as +category_ref_type:+ of a series
      # takes it.
      #
      # @param value [Symbol, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Symbol? value) -> Symbol?
      def category_ref_type=(value)
        @options[:cat_ref_type] = value
      end

      # Gets the place of this series among those of the chart, from 0.
      #
      # @return [Integer, nil]
      # @api public
      #: () -> Integer?
      def order
        @options[:order]
      end

      # Sets the place of this series among those of the chart, from 0.
      #
      # @param value [Integer, nil]
      # @return [Integer, nil]
      # @api public
      #: (Integer? value) -> Integer?
      def order=(value)
        @options[:order] = value
      end

      # Gets the axis (:primary or :secondary) for this series.
      #
      # @return [Symbol, String, nil]
      # @deprecated Removed in 0.4.0. Use {#secondary_axis?}.
      # @api public
      #: () -> (Symbol | String | nil)
      def axis
        Deprecation.warn("ChartBuilder::SeriesBuilder#axis is deprecated and will be removed in 0.4.0; use secondary_axis?.")
        Elements.frozen_value(@options[:axis])
      end

      # Sets the axis for this series.
      #
      # @param value [Symbol, String, nil]
      # @return [Symbol, String, nil]
      # @deprecated Removed in 0.4.0. Use {#secondary_axis=}.
      # @api public
      #: (Symbol | String | nil value) -> (Symbol | String | nil)
      def axis=(value)
        Deprecation.warn("ChartBuilder::SeriesBuilder#axis= is deprecated and will be removed in 0.4.0; use secondary_axis=.")
        @options[:axis] = value
        @options[:secondary_axis] = (value.to_s == "secondary")
        value
      end

      private

      # Holds what the keyword +key+ of a series is given, after the warnings and the checks that
      # +chart+ makes for it.
      #
      # @api private
      #: (Symbol key, untyped value, String setter) -> untyped
      def hold(key, value, setter)
        given = DslHelpers.validate_allowed_keywords({ key => value }, allowed: SERIES_KEYS, context: "ChartBuilder::SeriesBuilder##{setter}", changes: DslHelpers::CHART_SERIES_KEYWORDS)
        @options.update(DslHelpers.validate_chart_series!(DslHelpers.checked_chart_part(:series, given, "ChartBuilder::SeriesBuilder", [:series])))
      end

      # Returns the line, the fill, or the marker given to +setter+ as it was given, after the
      # warnings and the checks that +chart+ makes for the keyword +key+ of a series.
      #
      # @api private
      #: (Symbol key, untyped value, Array[Symbol] allowed, String setter) -> untyped
      def drawing_option(key, value, allowed, setter)
        value = DslHelpers.validate_allowed_keywords(value, allowed: allowed, context: setter) if value.is_a?(Hash)
        DslHelpers.validate_chart_series!(DslHelpers.checked_chart_part(:series, { key => value }, "ChartBuilder::SeriesBuilder", [:series])).fetch(key)
      end
    end
  end
end
