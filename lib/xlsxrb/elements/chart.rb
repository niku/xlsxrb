# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Manual layout of a part of a chart (<c:manualLayout> in <c:layout>): where the part is
    # and how large, as fractions of the chart.
    #
    # @example
    #   layout = Elements::ChartLayout.new(x_mode: :edge, y_mode: :edge, x: 0.7, y: 0.1, width: 0.25)
    #   layout.x #=> 0.7
    #   layout.width #=> 0.25
    #
    # @api public
    class ChartLayout
      include MetadataRecord

      REMOVED_KEYWORDS = { w: "use :width", h: "use :height", w_mode: "use :width_mode", h_mode: "use :height_mode" }.freeze

      value_attributes :target, :x_mode, :y_mode, :width_mode, :height_mode, :x, :y, :width, :height

      # What the layout places (`:inner` or `:outer`), or nil.
      attr_reader :target #: (Symbol | String)?
      # How +x+ is read (`:edge` or `:factor`), or nil.
      attr_reader :x_mode #: (Symbol | String)?
      # How +y+ is read (`:edge` or `:factor`), or nil.
      attr_reader :y_mode #: (Symbol | String)?
      # Horizontal position as a fraction of the chart width, or nil.
      attr_reader :x #: Float?
      # Vertical position as a fraction of the chart height, or nil.
      attr_reader :y #: Float?
      # Width as a fraction of the chart width, or nil.
      attr_reader :width #: Float?
      # Height as a fraction of the chart height, or nil.
      attr_reader :height #: Float?
      # How +width+ is read (`:edge` or `:factor`), or nil.
      attr_reader :width_mode #: (Symbol | String)?
      # How +height+ is read (`:edge` or `:factor`), or nil.
      attr_reader :height_mode #: (Symbol | String)?

      # @param target [Symbol, String, nil] What the layout places; an OOXML name such as "inner" becomes its Symbol.
      # @param x_mode [Symbol, String, nil] How +x+ is read.
      # @param y_mode [Symbol, String, nil] How +y+ is read.
      # @param width_mode [Symbol, String, nil] How the width is read.
      # @param height_mode [Symbol, String, nil] How the height is read.
      # @param x [Numeric, nil] Horizontal position; kept as a Float.
      # @param y [Numeric, nil] Vertical position; kept as a Float.
      # @param width [Numeric, nil] Width; kept as a Float.
      # @param height [Numeric, nil] Height; kept as a Float.
      #: (?target: (Symbol | String)?, ?x_mode: (Symbol | String)?, ?y_mode: (Symbol | String)?, ?width_mode: (Symbol | String)?, ?height_mode: (Symbol | String)?, ?x: Numeric?, ?y: Numeric?, ?width: Numeric?, ?height: Numeric?) -> void
      def initialize(target: nil, x_mode: nil, y_mode: nil, width_mode: nil, height_mode: nil, x: nil, y: nil, width: nil, height: nil) # rubocop:disable Naming/MethodParameterName
        @target = Enums.from_xml(:chart_layout_target, target)
        @x_mode = Enums.from_xml(:chart_layout_mode, x_mode)
        @y_mode = Enums.from_xml(:chart_layout_mode, y_mode)
        @width_mode = Enums.from_xml(:chart_layout_mode, width_mode)
        @height_mode = Enums.from_xml(:chart_layout_mode, height_mode)
        @x = MetadataRecord.float(x)
        @y = MetadataRecord.float(y)
        @width = MetadataRecord.float(width)
        @height = MetadataRecord.float(height)
        freeze
      end
    end

    # Entry of a chart legend that is formatted or removed (<c:legendEntry>).
    #
    # @example
    #   entry = Elements::ChartLegendEntry.new(index: 1, delete: true)
    #   entry.index #=> 1
    #   entry.delete? #=> true
    #
    # @api public
    class ChartLegendEntry
      include MetadataRecord

      REMOVED_KEYWORDS = { idx: "use :index" }.freeze

      value_attributes :index, :delete, :font

      # 0-based index of the entry in the legend, or nil.
      attr_reader :index #: Integer?
      # Font options of the entry, or nil.
      attr_reader :font #: Hash[Symbol, untyped]?

      # @param index [Integer, nil] 0-based index of the entry in the legend.
      # @param delete [Boolean, nil] Whether the entry is removed from the legend.
      # @param font [Hash, nil] Font options of the entry; a file holds them only for an entry that is not removed.
      #: (?index: Integer?, ?delete: bool?, ?font: Hash[Symbol, untyped]?) -> void
      def initialize(index: nil, delete: nil, font: nil)
        @index = index
        @delete = delete
        @font = font
        freeze
      end

      # Returns whether the entry is removed from the legend.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def delete?
        @delete ? true : false
      end
    end

    # Legend of a chart (<c:legend>).
    #
    # @example
    #   legend = Elements::ChartLegend.new(position: :bottom, entries: [{ index: 0, delete: true }])
    #   legend.position        #=> :bottom
    #   legend.entries.first   #=> #<Xlsxrb::Elements::ChartLegendEntry index=0, delete=true, font=nil>
    #
    # @example Read the border and the fill of a legend
    #   legend = Elements::ChartLegend.new(line: { color: "FF0000", width: 1.5 }, fill: { none: true })
    #   legend.line.width      #=> 1.5
    #   legend.line.color.rgb  #=> "FF0000"
    #   legend.fill.none?      #=> true
    #
    # @api public
    class ChartLegend
      include MetadataRecord

      REMOVED_KEYWORDS = {
        fill_color: "use fill: { color: }", no_fill: "use fill: { none: true }", line_color: "use line: { color: }",
        line_width: "use line: { width: }", line_dash: "use line: { dash: }", no_line: "use line: { none: true }"
      }.freeze # :nodoc:

      value_attributes :position, :overlay, :entries, :layout, :line, :fill, :font

      # Where the legend is (`:right`, `:left`, `:top`, `:bottom`, or `:top_right`), or nil.
      attr_reader :position #: (Symbol | String)?
      # Entries that are formatted or removed, or nil.
      attr_reader :entries #: Array[Elements::ChartLegendEntry]?
      # Manual layout of the legend, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Border line, or nil for a legend without one.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil for a legend that states none.
      attr_reader :fill #: Elements::DrawingFill?
      # Font options of the legend text, or nil.
      attr_reader :font #: Hash[Symbol, untyped]?

      # @param position [Symbol, String, nil] Where the legend is; an OOXML name such as "tr" becomes its Symbol.
      # @param overlay [Boolean, nil] Whether the legend overlaps the plot area.
      # @param entries [Array<Elements::ChartLegendEntry, Hash>, nil] Entries that are formatted or removed: each an
      #   {Elements::ChartLegendEntry}, or a Hash of its keywords.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout: an {Elements::ChartLayout}, or a Hash of its keywords.
      # @param line [Elements::DrawingLine, Hash, nil] Border line: `{ color:, width:, dash: }`, the width in points, or
      #   `{ none: true }`.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill: `{ color: }` or `{ none: true }`.
      # @param font [Hash, nil] Font options of the legend text.
      # @raise [ArgumentError] If +entries+ or +layout+ is of another kind, a Hash has an unknown key, or +line:+ or
      #   +fill:+ has a value that the keyword of the legend of +chart+ rejects.
      #: (?position: (Symbol | String)?, ?overlay: bool?, ?entries: Array[Elements::ChartLegendEntry | Hash[Symbol, untyped]]?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: Hash[Symbol, untyped]?) -> void
      def initialize(position: nil, overlay: nil, entries: nil, layout: nil, line: nil, fill: nil, font: nil)
        box = ChartLegend.box_from_ooxml(DslHelpers.chart_part_drawing(:legend_box, { line: line, fill: fill }.compact, [:legend]))
        @position = Enums.from_xml(:chart_legend_position, position)
        @overlay = overlay
        @entries = MetadataRecord.parts(ChartLegendEntry, :entries, entries)
        @layout = MetadataRecord.part(ChartLayout, :layout, layout)
        @line = box.fetch(:line)
        @fill = box.fetch(:fill)
        @font = font
        freeze
      end

      # Returns the border line and the fill of a legend that a file has.
      #
      # @api private
      #: (Hash[Symbol, untyped] held) -> { line: Elements::DrawingLine?, fill: Elements::DrawingFill? }
      def self.box_from_ooxml(held)
        {
          line: DrawingLine.from_ooxml(none: held[:no_line], color: held[:line_color], width_points: held[:line_width], dash: held[:line_dash]),
          fill: DrawingFill.from_ooxml(none: held[:no_fill], color: held[:fill_color])
        }
      end

      # Returns the legend that a file has. Unlike {.new}, it takes a width outside the range of +line:+.
      #
      # @api private
      #: (Hash[Symbol, untyped] held) -> ChartLegend
      def self.from_ooxml(held)
        new(**held.except(*REMOVED_KEYWORDS.keys)).holding(box_from_ooxml(held))
      end

      # Returns the legend with +box+, its line and its fill, as they are.
      #
      # @api private
      #: (Hash[Symbol, untyped] box) -> self
      def holding(box)
        legend = dup
        box.each { |name, value| legend.instance_variable_set(:"@#{name}", value) }
        legend.freeze
      end

      # Returns a new legend with the given attributes replaced; nil clears an attribute.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [ChartLegend]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return self if changes.empty?

        # What a file gave is kept as it is, and only what is given is checked.
        kept = { line: line, fill: fill }.except(*changes.keys)
        super(**kept.transform_values { nil }, **changes).holding(kept)
      end

      # Returns whether the legend overlaps the plot area.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def overlay?
        @overlay ? true : false
      end
    end

    # Drawing chart entry (<c:chart>).
    # @api public
    class Chart
      include MetadataRecord

      OPTIONS_OF = :chart
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        anchor: "use :from_column, :from_row, :to_column, :to_row",
        from: "use :from_column, :from_row",
        to: "use :to_column, :to_row",
        r_id: "internal relationship ID is no longer a public attribute",
        target: "internal part path is no longer a public attribute"
      }.freeze

      value_attributes(
        :name, :title, :type, :series, :legend,
        :category_axis, :value_axis, :secondary_value_axis, :grouping,
        :gap_width, :overlap, :from_column, :from_row, :to_column,
        :to_row, :from_column_offset, :from_row_offset, :to_column_offset,
        :to_row_offset, :width_emu, :height_emu, :data_labels, :options,
        open_keywords: true
      )

      # Chart object name.
      attr_reader :name #: String?
      # Chart title text or options hash.
      attr_reader :title #: (String | Hash[Symbol, untyped])?
      # Chart type (`bar`, `column`, `line`, `pie`, etc.).
      attr_reader :type #: (String | Symbol)?
      # Chart data series specifications.
      attr_reader :series #: Array[untyped]?
      # Primary category axis configuration.
      attr_reader :category_axis #: untyped
      # Primary value axis configuration.
      attr_reader :value_axis #: untyped
      # Secondary value axis configuration.
      attr_reader :secondary_value_axis #: untyped
      # Bar/column grouping mode.
      attr_reader :grouping #: untyped
      # Bar/column gap width percentage.
      attr_reader :gap_width #: untyped
      # Bar/column overlap percentage.
      attr_reader :overlap #: untyped
      # 0-based starting column index.
      attr_reader :from_column #: untyped
      # 0-based starting row index.
      attr_reader :from_row #: untyped
      # 0-based ending column index.
      attr_reader :to_column #: untyped
      # 0-based ending row index.
      attr_reader :to_row #: untyped
      # Starting column offset in points.
      attr_reader :from_column_offset #: Float?
      # Starting row offset in points.
      attr_reader :from_row_offset #: Float?
      # Ending column offset in points.
      attr_reader :to_column_offset #: Float?
      # Ending row offset in points.
      attr_reader :to_row_offset #: Float?
      # Width in EMUs (English Metric Units) of a drawing that has no ending cell, or nil.
      attr_reader :width_emu #: Integer?
      # Height in EMUs of a drawing that has no ending cell, or nil.
      attr_reader :height_emu #: Integer?
      # Data labels configuration.
      attr_reader :data_labels #: untyped

      # Returns the legend, or nil for a chart without one. A chart that was made without `legend:`
      # returns nil too, and is written with a legend at the right; {#to_h} has `legend: false` for a
      # chart without a legend.
      #
      # @return [Elements::ChartLegend, nil]
      # @api public
      #: () -> Elements::ChartLegend?
      def legend
        @legend || nil
      end

      #: (?name: String?, ?title: (String | Hash[Symbol, untyped])?, ?type: (String | Symbol)?, ?series: Array[untyped]?, ?legend: (Elements::ChartLegend | Hash[Symbol, untyped] | false)?, ?category_axis: untyped, ?value_axis: untyped, ?secondary_value_axis: untyped, ?grouping: untyped, ?gap_width: untyped, ?overlap: untyped, ?from_column: untyped, ?from_row: untyped, ?to_column: untyped, ?to_row: untyped, ?from_column_offset: Numeric?, ?from_row_offset: Numeric?, ?to_column_offset: Numeric?, ?to_row_offset: Numeric?, ?width_emu: Integer?, ?height_emu: Integer?, ?data_labels: untyped?, **untyped) -> void
      def initialize(name: nil, title: nil, type: nil, series: nil, legend: nil, category_axis: nil, value_axis: nil, secondary_value_axis: nil, grouping: nil, gap_width: nil, overlap: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, data_labels: nil, **opts)
        @name = name
        @title = title
        @type = Enums.from_xml(:chart_type, type)
        @series = series&.map { |entry| normalize_enums(entry, SERIES_ENUMS) }
        @legend = MetadataRecord.part(ChartLegend, :legend, legend, removable: true)
        @category_axis = normalize_enums(category_axis, AXIS_ENUMS)
        @value_axis = normalize_enums(value_axis, AXIS_ENUMS)
        @secondary_value_axis = normalize_enums(secondary_value_axis, AXIS_ENUMS)
        @grouping = Enums.from_xml(:chart_grouping, grouping)
        @gap_width = gap_width
        @overlap = overlap
        @from_column = from_column
        @from_row = from_row
        @to_column = to_column
        @to_row = to_row
        @from_column_offset = MetadataRecord.float(from_column_offset)
        @from_row_offset = MetadataRecord.float(from_row_offset)
        @to_column_offset = MetadataRecord.float(to_column_offset)
        @to_row_offset = MetadataRecord.float(to_row_offset)
        @width_emu = width_emu
        @height_emu = height_emu
        @data_labels = normalize_enums(data_labels, DATA_LABELS_ENUMS)
        @options = (normalize_enums(opts, OPTION_ENUMS) unless opts.empty?)
        freeze
      end

      # Returns a copy with the given attributes replaced. A size takes the place of the end of the
      # chart, and bars that a new +grouping:+ stacks get the overlap that puts them on each other.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Chart]
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        held = to_h
        super(**DslHelpers.resized_drawing(changes, held), **DslHelpers.regrouped_chart(changes, held), **changes)
      end

      # Which enum category each chart option holds, by key. A nested Hash describes the option
      # Hash, or each Hash in the Array, found under that key. The entry under nil applies when
      # something other than a Hash or an Array is given there.
      LAYOUT_ENUMS = {
        target: :chart_layout_target,
        x_mode: :chart_layout_mode,
        y_mode: :chart_layout_mode,
        width_mode: :chart_layout_mode,
        height_mode: :chart_layout_mode
      }.freeze
      DATA_LABELS_ENUMS = {
        position: :chart_data_label_position,
        labels: { position: :chart_data_label_position, layout: LAYOUT_ENUMS }.freeze
      }.freeze
      DISP_UNITS_ENUMS = { nil => :chart_built_in_unit, built_in_unit: :chart_built_in_unit }.freeze
      AXIS_ENUMS = {
        orientation: :chart_axis_orientation,
        position: :chart_axis_position,
        tick_label_position: :chart_tick_label_position,
        major_tick_mark: :chart_tick_mark,
        minor_tick_mark: :chart_tick_mark,
        crosses: :chart_axis_crosses,
        cross_between: :chart_axis_cross_between,
        label_alignment: :chart_label_alignment,
        base_time_unit: :chart_time_unit,
        major_time_unit: :chart_time_unit,
        minor_time_unit: :chart_time_unit,
        display_units: DISP_UNITS_ENUMS
      }.freeze
      TRENDLINE_ENUMS = { type: :chart_trendline_type, label: { layout: LAYOUT_ENUMS }.freeze }.freeze
      ERROR_BARS_ENUMS = { direction: :chart_error_direction, bar_type: :chart_error_bar_type, value_type: :chart_error_value_type }.freeze
      SERIES_ENUMS = {
        type: :chart_type,
        grouping: :chart_grouping,
        shape: :chart_bar_shape,
        marker_symbol: :chart_marker_style,
        marker: { symbol: :chart_marker_style }.freeze,
        data_labels: DATA_LABELS_ENUMS,
        data_points: { marker_symbol: :chart_marker_style }.freeze,
        trendlines: TRENDLINE_ENUMS,
        error_bars: ERROR_BARS_ENUMS
      }.freeze
      OPTION_ENUMS = {
        edit_as: :edit_as,
        bar_direction: :chart_bar_direction,
        display_blanks_as: :chart_display_blanks_as,
        scatter_style: :chart_scatter_style,
        radar_style: :chart_radar_style,
        bar_shape: :chart_bar_shape,
        size_represents: :chart_size_represents,
        of_pie_type: :chart_of_pie_type,
        split_type: :chart_split_type,
        cat_axis_orientation: :chart_axis_orientation,
        val_axis_orientation: :chart_axis_orientation,
        sec_val_axis_orientation: :chart_axis_orientation,
        ser_axis_orientation: :chart_axis_orientation,
        cat_axis_pos: :chart_axis_position,
        val_axis_pos: :chart_axis_position,
        sec_val_axis_pos: :chart_axis_position,
        ser_axis_pos: :chart_axis_position,
        cat_axis_tick_lbl_pos: :chart_tick_label_position,
        val_axis_tick_lbl_pos: :chart_tick_label_position,
        sec_val_axis_tick_lbl_pos: :chart_tick_label_position,
        ser_axis_tick_lbl_pos: :chart_tick_label_position,
        cat_axis_major_tick_mark: :chart_tick_mark,
        cat_axis_minor_tick_mark: :chart_tick_mark,
        val_axis_major_tick_mark: :chart_tick_mark,
        val_axis_minor_tick_mark: :chart_tick_mark,
        sec_val_axis_major_tick_mark: :chart_tick_mark,
        sec_val_axis_minor_tick_mark: :chart_tick_mark,
        ser_axis_major_tick_mark: :chart_tick_mark,
        ser_axis_minor_tick_mark: :chart_tick_mark,
        cat_axis_crosses: :chart_axis_crosses,
        val_axis_crosses: :chart_axis_crosses,
        sec_val_axis_crosses: :chart_axis_crosses,
        cat_axis_lbl_algn: :chart_label_alignment,
        cat_axis_cross_between: :chart_axis_cross_between,
        val_axis_cross_between: :chart_axis_cross_between,
        sec_val_axis_cross_between: :chart_axis_cross_between,
        cat_axis_base_time_unit: :chart_time_unit,
        cat_axis_major_time_unit: :chart_time_unit,
        cat_axis_minor_time_unit: :chart_time_unit,
        cat_axis_disp_units: DISP_UNITS_ENUMS,
        val_axis_disp_units: DISP_UNITS_ENUMS,
        sec_val_axis_disp_units: DISP_UNITS_ENUMS,
        plot_area_layout: LAYOUT_ENUMS,
        title_layout: LAYOUT_ENUMS,
        cat_axis_title_layout: LAYOUT_ENUMS,
        val_axis_title_layout: LAYOUT_ENUMS,
        sec_val_axis_title_layout: LAYOUT_ENUMS,
        series_axis: AXIS_ENUMS,
        print_settings: { page_setup: { orientation: :orientation }.freeze }.freeze,
        pivot_formats: { marker: { symbol: :chart_marker_style }.freeze }.freeze
      }.freeze
      private_constant :LAYOUT_ENUMS, :DATA_LABELS_ENUMS, :DISP_UNITS_ENUMS, :AXIS_ENUMS,
                       :TRENDLINE_ENUMS, :ERROR_BARS_ENUMS, :SERIES_ENUMS, :OPTION_ENUMS

      private

      # Returns +value+ with the enum values that +enums+ names converted through {Enums}.
      #: (untyped value, untyped enums) -> untyped
      def normalize_enums(value, enums)
        case enums
        when Symbol
          Enums.from_xml(enums, value)
        when Hash
          case value
          when Hash then value.to_h { |key, item| [key, normalize_enums(item, enums[key])] }
          when Array then value.map { |item| normalize_enums(item, enums) }
          else normalize_enums(value, enums[nil])
          end
        else
          value
        end
      end
    end
  end
end
