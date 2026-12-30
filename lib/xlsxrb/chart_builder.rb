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
  # A reader returns what its setter was given, a Hash or a value object. The chart of the built
  # workbook has value objects for all of them.
  #
  # @api public
  class ChartBuilder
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
      return Elements.frozen_value(@options[:title]) if kwargs.empty?

      hold(:title, kwargs, "title")
      nil
    end

    # Sets the chart title.
    #
    # @param value [String, Hash{Symbol => Object}, nil]
    # @return [String, Hash{Symbol => Object}, nil]
    # @api public
    #: (String | Hash[Symbol, untyped] | nil value) -> (String | Hash[Symbol, untyped] | nil)
    def title=(value)
      hold(:title, value, "title=")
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
    def series(**kwargs)
      return Elements.frozen_value(@options[:series] || []) if kwargs.empty? && !block_given?

      builder = SeriesBuilder.new
      builder.options.update(DslHelpers.checked_chart_part(:series, kwargs, [[:series]], "ChartBuilder#series"))
      yield builder if block_given?
      (@options[:series] ||= []) << builder.options
      nil
    end

    # Sets series array.
    #
    # @param value [Array<Hash{Symbol => Object}>, Hash{Symbol => Object}]
    # @return [Array<Hash{Symbol => Object}>]
    # @api public
    #: (Array[Hash[Symbol, untyped]] | Hash[Symbol, untyped] value) -> (Array[Hash[Symbol, untyped]] | Hash[Symbol, untyped])
    def series=(value)
      @options[:series] = DslHelpers.chart_series_list(value || []).map do |item|
        DslHelpers.checked_chart_part(:series, item, [[:series]], "ChartBuilder#series=")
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
      return Elements.frozen_value(@options[:legend]) if kwargs.empty?

      hold(:legend, kwargs, "legend")
      nil
    end

    # Sets the legend property. `false` writes the chart without a legend, which it has otherwise.
    #
    # @param value [Hash{Symbol => Object}, Elements::ChartLegend, false, nil]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def legend=(value)
      hold(:legend, value, "legend=")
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
      return Elements.frozen_value(@options[:plot_area]) if kwargs.empty?

      hold(:plot_area, kwargs, "plot_area")
      nil
    end

    # Sets the plot_area property.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def plot_area=(value)
      hold(:plot_area, value, "plot_area=")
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
      return Elements.frozen_value(@options[:chart_space]) if kwargs.empty?

      hold(:chart_space, kwargs, "chart_space")
      nil
    end

    # Sets the chart_space property.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def chart_space=(value)
      hold(:chart_space, value, "chart_space=")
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
      return Elements.frozen_value(@options[:data_labels]) if kwargs.empty?

      hold(:data_labels, kwargs, "data_labels")
      nil
    end

    # Sets data labels.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def data_labels=(value)
      hold(:data_labels, value, "data_labels=")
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
      return Elements.frozen_value(@options[:view_3d]) if kwargs.empty?

      hold(:view_3d, kwargs, "view_3d")
      nil
    end

    # Sets 3D view properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def view_3d=(value)
      hold(:view_3d, value, "view_3d=")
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
      return Elements.frozen_value(@options[:category_axis]) if kwargs.empty?

      hold(:category_axis, kwargs, "category_axis")
      nil
    end

    # Sets category axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def category_axis=(value)
      hold(:category_axis, value, "category_axis=")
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
      return Elements.frozen_value(@options[:value_axis]) if kwargs.empty?

      hold(:value_axis, kwargs, "value_axis")
      nil
    end

    # Sets value axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def value_axis=(value)
      hold(:value_axis, value, "value_axis=")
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
      return Elements.frozen_value(@options[:secondary_value_axis]) if kwargs.empty?

      hold(:secondary_value_axis, kwargs, "secondary_value_axis")
      nil
    end

    # Sets secondary value axis properties.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def secondary_value_axis=(value)
      hold(:secondary_value_axis, value, "secondary_value_axis=")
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
      return Elements.frozen_value(@options[:data_table]) if kwargs.empty?

      hold(:data_table, kwargs, "data_table")
      nil
    end

    # Sets the chart data table configuration (`<c:dTable>`).
    # Passing `true` enables horizontal/vertical borders, outline, and legend keys, and `false` or nil takes the table away.
    #
    # @param value [Boolean, Hash, nil]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def data_table=(value)
      hold(:data_table, value, "data_table=")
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
      return Elements.frozen_value(@options[:series_axis]) if kwargs.empty?

      hold(:series_axis, kwargs, "series_axis")
      nil
    end

    # Sets series axis (`<c:serAx>`) properties for 3D charts.
    #
    # @param value [Object]
    # @return [Object]
    # @api public
    #: (untyped value) -> untyped
    def series_axis=(value)
      hold(:series_axis, value, "series_axis=")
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
      @options[:first_slice_angle]
    end

    # Sets the angle of the first pie/doughnut slice in degrees (`<c:firstSliceAng>`, 0..360).
    #
    # @param value [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Integer? value) -> Integer?
    def first_slice_angle=(value)
      @options[:first_slice_angle] = value
    end

    private

    PART_KINDS = { secondary_value_axis: :value_axis }.freeze
    private_constant :PART_KINDS

    # Holds the part of the chart that +setter+ is given as it was given, after the checks that +chart+
    # makes for it.
    #
    # @api private
    #: (Symbol name, untyped value, String setter) -> untyped
    def hold(name, value, setter)
      value = DslHelpers.checked_chart_part(PART_KINDS.fetch(name, name), value, [name], "ChartBuilder##{setter}")
      if name == :data_table && !value.is_a?(Hash) && !value.is_a?(Elements::ChartDataTable)
        # true stands for a table with everything, and a table that is turned off is none.
        value ? value = DslHelpers::CHART_DATA_TABLE : @options.delete(name)
      end
      @options[name] = value if value || name != :data_table
      value
    end

    # Builder for a single series entry in block-style chart definitions. A reader returns what its
    # setter was given, as those of {ChartBuilder} do.
    #
    # @api public
    class SeriesBuilder
      # Creates a new builder for a chart series definition.
      #: (**untyped kwargs) -> void
      def initialize(**kwargs)
        @options = DslHelpers.checked_chart_part(:series, kwargs, [[:series]], "ChartBuilder::SeriesBuilder#initialize")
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
        return Elements.frozen_value(@options[:marker]) if kwargs.empty?

        hold(:marker, kwargs, "marker")
        nil
      end

      # Sets marker for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def marker=(value)
        hold(:marker, value, "marker=")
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
        return Elements.frozen_value(@options[:fill]) if kwargs.empty?

        hold(:fill, kwargs, "fill")
        nil
      end

      # Sets fill for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def fill=(value)
        hold(:fill, value, "fill=")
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
        return Elements.frozen_value(@options[:line]) if kwargs.empty?

        hold(:line, kwargs, "line")
        nil
      end

      # Sets line for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def line=(value)
        hold(:line, value, "line=")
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
        return Elements.frozen_value(@options[:data_labels]) if kwargs.empty?

        hold(:data_labels, kwargs, "data_labels")
        nil
      end

      # Sets data labels for this series.
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def data_labels=(value)
        hold(:data_labels, value, "data_labels=")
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
        Elements.frozen_value(@options[:bubble_sizes])
      end

      # Sets the reference to the cells with the sizes of the bubbles of this series (e.g. "Sheet1!$C$2:$C$10").
      #
      # @param value [Object]
      # @return [Object]
      # @api public
      #: (untyped value) -> untyped
      def bubble_sizes=(value)
        @options[:bubble_sizes] = value
      end

      # Gets what the categories of this series are read as: +:number+ for numbers, or nil for texts.
      #
      # @return [Symbol, nil]
      # @api public
      #: () -> Symbol?
      def category_ref_type
        @options[:category_ref_type]
      end

      # Sets what the categories of this series are read as, as +category_ref_type:+ of a series
      # takes it.
      #
      # @param value [Symbol, nil]
      # @return [Symbol, nil]
      # @api public
      #: (Symbol? value) -> Symbol?
      def category_ref_type=(value)
        @options[:category_ref_type] = value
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

      private

      # Holds what the keyword +name+ of a series is given as it was given, after the checks that +chart+
      # makes for it.
      #
      # @api private
      #: (Symbol name, untyped value, String setter) -> untyped
      def hold(name, value, setter)
        setter = "ChartBuilder::SeriesBuilder##{setter}"
        @options.update(DslHelpers.checked_chart_part(:series, { name => value }, [[:series]], setter))
        value
      end
    end
  end
end
