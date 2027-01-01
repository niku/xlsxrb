# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # What the value objects of a chart and of its parts share. {DslHelpers::CHART_PARTS} says which values and
    # which parts the keywords of a class take: the constructor, {#with}, and the keywords of +chart+ check them there.
    # Such a class names its entry in PART, and the keywords that lead to it in +chart+, for messages, in PLACE.
    #
    # @api private
    module ChartRecord
      #: (Module base) -> void
      def self.included(base) # :nodoc:
        base.extend(ClassMethods)
        base.singleton_class.prepend(Keywords)
      end

      # Rejects the keywords that 0.4.0 removed with the ones that replace them.
      module Keywords # :nodoc: all
        # @rbs %a{rbs:test:skip}
        #: (**untyped kwargs) -> untyped
        def new(**kwargs)
          DslHelpers.reject_removed_chart_keywords(self, kwargs)
          super
        end
      end

      # Class-level helpers of the value objects of a chart.
      module ClassMethods
        # Returns an object with +members+ as they are: what a file has is held without a check.
        #
        # @param members [Hash{Symbol => Object}] The attributes that are not nil, the parts as value objects.
        # @return [Object]
        # @api private
        #: (Hash[Symbol, untyped] members) -> untyped
        def holding(members)
          allocate.hold(members)
        end
      end

      # Sets every attribute to its value in +members+, and freezes the object and what it holds.
      #
      # @return [self]
      # @raise [FrozenError] If the object was made.
      # @api private
      #: (Hash[Symbol, untyped] members) -> self
      def hold(members)
        lists = self.class.const_get(:VALUE_LISTS)
        self.class.const_get(:VALUE_IVARS).each do |name, ivar|
          value = members[name]
          value = EMPTY_ARRAY if value.nil? && lists.include?(name)
          instance_variable_set(ivar, value.is_a?(String) || value.is_a?(Enumerable) ? Elements.frozen_value(value) : value)
        end
        # DeepFreeze#freeze would go through the attributes again.
        Kernel.instance_method(:freeze).bind_call(self)
      end

      # Returns a new object with the given attributes replaced; nil clears an attribute. What is
      # not given is kept as it is, and only what is given is checked.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [self]
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        return self if changes.empty?

        DslHelpers.reject_removed_chart_keywords(self.class, changes)
        changes = StrictKeywords.normalize(self.class, changes)
        held = deconstruct_keys(nil)
        # A title that is given as a text keeps the look of the one it replaces.
        title = held[:title]
        changes = { **changes, title: title.with(text: changes[:title]) } if title && DslHelpers.text?(changes[:title])
        # A part that the object holds already, as itself or as its Hash, is taken as it is held.
        same = changes.select { |name, value| !value.nil? && held.key?(name) && (value == held[name] || value == plain_member(held[name])) }
        changed = self.class.holding({ **held.except(*changes.keys), **given_members(changes.except(*same.keys)), **held.slice(*same.keys) })
        DslHelpers.check_given_values(changed, changes, self) if DslHelpers.rejected_values(changed, changes).any? && !Deprecation.called_from_library?(through: "with")
        # What a loaded chart holds of its file is handed on as far as it still holds (ADR 0063).
        @kept ? @kept.carry(self, changed) : changed
      end

      private

      # Returns +value+ as {#to_h} has it.
      #: (untyped value) -> untyped
      def plain_member(value)
        value.is_a?(Array) ? value.map { |item| MetadataRecord.plain(item) } : MetadataRecord.plain(value)
      end

      # Holds what the constructor is given, after the checks.
      #: (**untyped given) -> void
      def hold_given(**given)
        hold(given_members(given))
      end

      #: (Hash[Symbol, untyped] given) -> Hash[Symbol, untyped]
      def given_members(given)
        DslHelpers.chart_members(self.class.const_get(:PART), given, self.class.const_get(:PLACE))
      end
    end

    # Number format of the numbers of an axis or of labels of a chart (<c:numFmt>).
    #
    # @example
    #   format = Elements::ChartNumberFormat.new(format_code: "0.0%")
    #   format.format_code     #=> "0.0%"
    #   format.source_linked?  #=> false
    #
    # @api public
    class ChartNumberFormat
      include MetadataRecord

      value_attributes :format_code, :source_linked

      # Number format code, or nil.
      attr_reader :format_code #: String?

      # @param format_code [String, nil] Number format code, such as "0.00".
      # @param source_linked [Boolean, nil] Whether the format of the cells is used in place of the code.
      #: (?format_code: String?, ?source_linked: bool?) -> void
      def initialize(format_code: nil, source_linked: nil)
        @format_code = format_code
        @source_linked = source_linked
        freeze
      end

      # Returns whether the format of the cells is used in place of the code.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def source_linked?
        @source_linked ? true : false
      end
    end

    # Manual layout of a part of a chart (<c:manualLayout> in <c:layout>): where the part is
    # and how large, as fractions of the chart.
    #
    # @example
    #   layout = Elements::ChartLayout.new(x_mode: :edge, y_mode: :edge, x: 0.7, y: 0.1, width: 0.25)
    #   layout.x      #=> 0.7
    #   layout.width  #=> 0.25
    #
    # @api public
    class ChartLayout
      include MetadataRecord
      include ChartRecord

      PART = :layout
      PLACE = %i[layout].freeze
      private_constant :PART, :PLACE

      value_attributes :target, :x_mode, :y_mode, :width_mode, :height_mode, :x, :y, :width, :height

      # What the layout places (+:inner+ or +:outer+), or nil.
      attr_reader :target #: (Symbol | String)?
      # How +x+ is read (+:edge+ or +:factor+), or nil.
      attr_reader :x_mode #: (Symbol | String)?
      # How +y+ is read (+:edge+ or +:factor+), or nil.
      attr_reader :y_mode #: (Symbol | String)?
      # How +width+ is read (+:edge+ or +:factor+), or nil.
      attr_reader :width_mode #: (Symbol | String)?
      # How +height+ is read (+:edge+ or +:factor+), or nil.
      attr_reader :height_mode #: (Symbol | String)?
      # Horizontal position as a fraction of the chart width, or nil.
      attr_reader :x #: Float?
      # Vertical position as a fraction of the chart height, or nil.
      attr_reader :y #: Float?
      # Width as a fraction of the chart width, or nil.
      attr_reader :width #: Float?
      # Height as a fraction of the chart height, or nil.
      attr_reader :height #: Float?

      # @param target [Symbol, String, nil] What the layout places (+:inner+ or +:outer+).
      # @param x_mode [Symbol, String, nil] How +x+ is read (+:edge+ or +:factor+).
      # @param y_mode [Symbol, String, nil] How +y+ is read (+:edge+ or +:factor+).
      # @param width_mode [Symbol, String, nil] How +width+ is read (+:edge+ or +:factor+).
      # @param height_mode [Symbol, String, nil] How +height+ is read (+:edge+ or +:factor+).
      # @param x [Numeric, nil] Horizontal position as a fraction of the chart width.
      # @param y [Numeric, nil] Vertical position as a fraction of the chart height.
      # @param width [Numeric, nil] Width as a fraction of the chart width.
      # @param height [Numeric, nil] Height as a fraction of the chart height.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?target: (Symbol | String)?, ?x_mode: (Symbol | String)?, ?y_mode: (Symbol | String)?, ?width_mode: (Symbol | String)?, ?height_mode: (Symbol | String)?, ?x: Numeric?, ?y: Numeric?, ?width: Numeric?, ?height: Numeric?) -> void
      def initialize(target: nil, x_mode: nil, y_mode: nil, width_mode: nil, height_mode: nil, x: nil, y: nil, width: nil, height: nil) # rubocop:disable Naming/MethodParameterName
        hold_given(
          target: target, x_mode: x_mode, y_mode: y_mode, width_mode: width_mode, height_mode: height_mode, x: x,
          y: y, width: width, height: height
        )
      end
    end

    # Entry of a chart legend that is formatted or removed (<c:legendEntry>).
    #
    # @example
    #   entry = Elements::ChartLegendEntry.new(index: 1, delete: true)
    #   entry.index    #=> 1
    #   entry.delete?  #=> true
    #
    # @api public
    class ChartLegendEntry
      include MetadataRecord
      include ChartRecord

      PART = :legend_entry
      PLACE = %i[entries].freeze
      private_constant :PART, :PLACE

      value_attributes :index, :delete, :font

      # 0-based index of the entry in the legend, or nil.
      attr_reader :index #: Integer?
      # Font of the entry, which a file has only for an entry that is not removed, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param index [Integer, nil] 0-based index of the entry in the legend.
      # @param delete [Boolean, nil] Whether the entry is removed from the legend.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the entry, which a file has only for an entry that is not removed.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?index: Integer?, ?delete: bool?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(index: nil, delete: nil, font: nil)
        hold_given(index: index, delete: delete, font: font)
      end

      # Returns whether the entry is removed from the legend.
      #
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
    #   legend = Elements::ChartLegend.new(position: :bottom, line: { color: "FF0000", width: 1.5 }, entries: [{ index: 0, delete: true }])
    #   legend.position               #=> :bottom
    #   legend.line.color.rgb         #=> "FF0000"
    #   legend.entries.first.delete?  #=> true
    #
    # @api public
    class ChartLegend
      include MetadataRecord
      include ChartRecord

      PART = :legend
      PLACE = %i[legend].freeze
      private_constant :PART, :PLACE

      value_attributes :position, :overlay, :entries, :layout, :line, :fill, :font
      value_lists :entries

      # Where the legend is (+:right+, +:left+, +:top+, +:bottom+, or +:top_right+), or nil.
      attr_reader :position #: (Symbol | String)?
      # Entries that are formatted or removed.
      attr_reader :entries #: Array[Elements::ChartLegendEntry]
      # Manual layout, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Border line, or nil for a legend without one.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil for a legend that states none.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param position [Symbol, String, nil] Where the legend is (+:right+, +:left+, +:top+, +:bottom+, or +:top_right+).
      # @param overlay [Boolean, nil] Whether the legend overlaps the plot area.
      # @param entries [Array<Elements::ChartLegendEntry, Hash>, nil] Entries that are formatted or removed.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout.
      # @param line [Elements::DrawingLine, Hash, nil] Border line, or nil for a legend without one.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill, or nil for a legend that states none.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?position: (Symbol | String)?, ?overlay: bool?, ?entries: Array[Elements::ChartLegendEntry | Hash[Symbol, untyped]]?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(position: nil, overlay: nil, entries: nil, layout: nil, line: nil, fill: nil, font: nil)
        hold_given(
          position: position, overlay: overlay, entries: entries, layout: layout, line: line, fill: fill, font: font
        )
      end

      # Returns whether the legend overlaps the plot area.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def overlay?
        @overlay ? true : false
      end
    end

    # Lines of a chart that have nothing but their look: the gridlines of an axis, drop lines, high-low lines, the lines
    # between the bars or the slices of two series, and the leader lines of data labels. Without a line they are drawn as
    # Excel draws them.
    #
    # @example
    #   lines = Elements::ChartLines.new(line: { color: "D9D9D9", width: 0.5 })
    #   lines.line.color.rgb  #=> "D9D9D9"
    #
    # @api public
    class ChartLines
      include MetadataRecord
      include ChartRecord

      PART = :rule
      PLACE = %i[lines].freeze
      private_constant :PART, :PLACE

      value_attributes :line

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?

      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?line: (Elements::DrawingLine | Hash[Symbol, untyped])?) -> void
      def initialize(line: nil)
        hold_given(line: line)
      end
    end

    # The floor, the side wall, or the back wall of a 3-D chart.
    #
    # @api public
    class ChartWall
      include MetadataRecord
      include ChartRecord

      PART = :wall
      PLACE = %i[wall].freeze
      private_constant :PART, :PLACE

      value_attributes :line, :fill

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(line: nil, fill: nil)
        hold_given(line: line, fill: fill)
      end
    end

    # The bars of a line chart that go up, or those that go down.
    #
    # @api public
    class ChartUpDownBar
      include MetadataRecord
      include ChartRecord

      PART = :bar
      PLACE = %i[up_down_bar].freeze
      private_constant :PART, :PLACE

      value_attributes :line, :fill

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(line: nil, fill: nil)
        hold_given(line: line, fill: fill)
      end
    end

    # The bars between the first and the last series of a line chart (<c:upDownBars>).
    #
    # @example
    #   bars = Elements::ChartUpDownBars.new(gap_width: 150, up_bars: { fill: { color: "00B050" } })
    #   bars.up_bars.fill.color.rgb  #=> "00B050"
    #
    # @api public
    class ChartUpDownBars
      include MetadataRecord
      include ChartRecord

      PART = :up_down_bars
      PLACE = %i[up_down_bars].freeze
      private_constant :PART, :PLACE

      value_attributes :gap_width, :up_bars, :down_bars

      # Space between the bars in percent of their width, or nil.
      attr_reader :gap_width #: Integer?
      # Look of the bars that go up, or nil.
      attr_reader :up_bars #: Elements::ChartUpDownBar?
      # Look of the bars that go down, or nil.
      attr_reader :down_bars #: Elements::ChartUpDownBar?

      # @param gap_width [Integer, nil] Space between the bars in percent of their width.
      # @param up_bars [Elements::ChartUpDownBar, Hash, nil] Look of the bars that go up.
      # @param down_bars [Elements::ChartUpDownBar, Hash, nil] Look of the bars that go down.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?gap_width: Integer?, ?up_bars: (Elements::ChartUpDownBar | Hash[Symbol, untyped])?, ?down_bars: (Elements::ChartUpDownBar | Hash[Symbol, untyped])?) -> void
      def initialize(gap_width: nil, up_bars: nil, down_bars: nil)
        hold_given(gap_width: gap_width, up_bars: up_bars, down_bars: down_bars)
      end
    end

    # The marker of the points of a series, of one data point, or of a pivot format (<c:marker>).
    #
    # @example
    #   marker = Elements::ChartMarker.new(symbol: :circle, size: 7, fill: { color: "FFFFFF" })
    #   marker.symbol  #=> :circle
    #
    # @api public
    class ChartMarker
      include MetadataRecord
      include ChartRecord

      PART = :marker
      PLACE = %i[marker].freeze
      private_constant :PART, :PLACE

      value_attributes :symbol, :size, :line, :fill

      # Shape, such as +:circle+ or +:none+, or nil.
      attr_reader :symbol #: (Symbol | String)?
      # Size in points, from 2 to 72, or nil.
      attr_reader :size #: Integer?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param symbol [Symbol, String, nil] Shape, such as +:circle+ or +:none+.
      # @param size [Integer, nil] Size in points, from 2 to 72.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?symbol: (Symbol | String)?, ?size: Integer?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(symbol: nil, size: nil, line: nil, fill: nil)
        hold_given(symbol: symbol, size: size, line: line, fill: fill)
      end
    end

    # A point of a series that is drawn in its own way (<c:dPt>).
    #
    # @example
    #   point = Elements::ChartDataPoint.new(index: 2, explosion: 10, fill: { color: "FF0000" })
    #   point.index  #=> 2
    #
    # @api public
    class ChartDataPoint
      include MetadataRecord
      include ChartRecord

      PART = :data_point
      PLACE = %i[data_points].freeze
      private_constant :PART, :PLACE

      value_attributes :index, :invert_if_negative, :bubble_3d, :explosion, :marker, :line, :fill

      # 0-based index of the point in the series, or nil.
      attr_reader :index #: Integer?
      # How far a slice is moved out, in percent of the radius, or nil.
      attr_reader :explosion #: Integer?
      # Marker, or nil.
      attr_reader :marker #: Elements::ChartMarker?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param index [Integer, nil] 0-based index of the point in the series.
      # @param invert_if_negative [Boolean, nil] Whether the colors of a bar below zero are inverted.
      # @param bubble_3d [Boolean, nil] Whether the bubble is drawn as a ball.
      # @param explosion [Integer, nil] How far a slice is moved out, in percent of the radius.
      # @param marker [Elements::ChartMarker, Hash, nil] Marker.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?index: Integer?, ?invert_if_negative: bool?, ?bubble_3d: bool?, ?explosion: Integer?, ?marker: (Elements::ChartMarker | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(index: nil, invert_if_negative: nil, bubble_3d: nil, explosion: nil, marker: nil, line: nil, fill: nil)
        hold_given(
          index: index, invert_if_negative: invert_if_negative, bubble_3d: bubble_3d, explosion: explosion,
          marker: marker, line: line, fill: fill
        )
      end

      # Returns whether the colors of a bar below zero are inverted.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def invert_if_negative?
        @invert_if_negative ? true : false
      end

      # Returns whether the bubble is drawn as a ball.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bubble_3d?
        @bubble_3d ? true : false
      end
    end

    # The label of one point of a series (<c:dLbl>).
    #
    # @example
    #   label = Elements::ChartDataLabel.new(index: 0, text: "Peak", position: :top)
    #   label.delete?  #=> false
    #
    # @api public
    class ChartDataLabel
      include MetadataRecord
      include ChartRecord

      PART = :data_label
      PLACE = %i[labels].freeze
      private_constant :PART, :PLACE

      value_attributes(
        :index, :delete, :text, :number_format, :position, :show_legend_key, :show_value, :show_category_name,
        :show_series_name, :show_percent, :show_bubble_size, :separator, :layout, :line, :fill, :font
      )

      # 0-based index of the point in the series, or nil.
      attr_reader :index #: Integer?
      # Text in place of the value, or nil.
      attr_reader :text #: String?
      # Number format, or nil.
      attr_reader :number_format #: Elements::ChartNumberFormat?
      # Place of the label at its point, such as +:out_end+, or nil.
      attr_reader :position #: (Symbol | String)?
      # Text between two parts of a label, or nil.
      attr_reader :separator #: String?
      # Manual layout: its x and its y, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param index [Integer, nil] 0-based index of the point in the series.
      # @param delete [Boolean, nil] Whether the point has no label.
      # @param text [String, nil] Text in place of the value.
      # @param number_format [Elements::ChartNumberFormat, Hash, String, nil] Number format, or its code.
      # @param position [Symbol, String, nil] Place of the label at its point, such as +:out_end+.
      # @param show_legend_key [Boolean, nil] Whether a label has the key of the legend.
      # @param show_value [Boolean, nil] Whether a label has the value.
      # @param show_category_name [Boolean, nil] Whether a label has the category.
      # @param show_series_name [Boolean, nil] Whether a label has the name of the series.
      # @param show_percent [Boolean, nil] Whether a label has the share of the value in percent.
      # @param show_bubble_size [Boolean, nil] Whether a label has the size of the bubble.
      # @param separator [String, nil] Text between two parts of a label.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout: its x and its y.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?index: Integer?, ?delete: bool?, ?text: String?, ?number_format: (Elements::ChartNumberFormat | Hash[Symbol, untyped] | String)?, ?position: (Symbol | String)?, ?show_legend_key: bool?, ?show_value: bool?, ?show_category_name: bool?, ?show_series_name: bool?, ?show_percent: bool?, ?show_bubble_size: bool?, ?separator: String?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(index: nil, delete: nil, text: nil, number_format: nil, position: nil, show_legend_key: nil, show_value: nil, show_category_name: nil, show_series_name: nil, show_percent: nil, show_bubble_size: nil, separator: nil, layout: nil, line: nil, fill: nil, font: nil)
        hold_given(
          index: index, delete: delete, text: text, number_format: number_format, position: position,
          show_legend_key: show_legend_key, show_value: show_value, show_category_name: show_category_name,
          show_series_name: show_series_name, show_percent: show_percent, show_bubble_size: show_bubble_size,
          separator: separator, layout: layout, line: line, fill: fill, font: font
        )
      end

      # Returns whether the point has no label.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def delete?
        @delete ? true : false
      end

      # Returns whether a label has the key of the legend.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_legend_key?
        @show_legend_key ? true : false
      end

      # Returns whether a label has the value.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_value?
        @show_value ? true : false
      end

      # Returns whether a label has the category.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_category_name?
        @show_category_name ? true : false
      end

      # Returns whether a label has the name of the series.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_series_name?
        @show_series_name ? true : false
      end

      # Returns whether a label has the share of the value in percent.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_percent?
        @show_percent ? true : false
      end

      # Returns whether a label has the size of the bubble.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_bubble_size?
        @show_bubble_size ? true : false
      end
    end

    # The data labels of a chart or of a series (<c:dLbls>).
    #
    # @example
    #   labels = Elements::ChartDataLabels.new(show_value: true, number_format: "0.0", labels: [{ index: 3, delete: true }])
    #   labels.show_value?           #=> true
    #   labels.labels.first.delete?  #=> true
    #
    # @api public
    class ChartDataLabels
      include MetadataRecord
      include ChartRecord

      PART = :data_labels
      PLACE = %i[data_labels].freeze
      private_constant :PART, :PLACE

      value_attributes(
        :number_format, :position, :show_legend_key, :show_value, :show_category_name, :show_series_name,
        :show_percent, :show_bubble_size, :show_leader_lines, :separator, :labels, :leader_lines, :line, :fill,
        :font
      )
      value_lists :labels

      # Number format, or nil.
      attr_reader :number_format #: Elements::ChartNumberFormat?
      # Place of the labels at their points, such as +:out_end+, or nil.
      attr_reader :position #: (Symbol | String)?
      # Text between two parts of a label, or nil.
      attr_reader :separator #: String?
      # Labels of single points.
      attr_reader :labels #: Array[Elements::ChartDataLabel]
      # Look of the leader lines, or nil.
      attr_reader :leader_lines #: Elements::ChartLines?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param number_format [Elements::ChartNumberFormat, Hash, String, nil] Number format, or its code.
      # @param position [Symbol, String, nil] Place of the labels at their points, such as +:out_end+.
      # @param show_legend_key [Boolean, nil] Whether a label has the key of the legend.
      # @param show_value [Boolean, nil] Whether a label has the value.
      # @param show_category_name [Boolean, nil] Whether a label has the category.
      # @param show_series_name [Boolean, nil] Whether a label has the name of the series.
      # @param show_percent [Boolean, nil] Whether a label has the share of the value in percent.
      # @param show_bubble_size [Boolean, nil] Whether a label has the size of the bubble.
      # @param show_leader_lines [Boolean, nil] Whether lines lead from the labels to the slices of a pie.
      # @param separator [String, nil] Text between two parts of a label.
      # @param labels [Array<Elements::ChartDataLabel, Hash>, nil] Labels of single points.
      # @param leader_lines [Elements::ChartLines, Hash, nil] Look of the leader lines.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?number_format: (Elements::ChartNumberFormat | Hash[Symbol, untyped] | String)?, ?position: (Symbol | String)?, ?show_legend_key: bool?, ?show_value: bool?, ?show_category_name: bool?, ?show_series_name: bool?, ?show_percent: bool?, ?show_bubble_size: bool?, ?show_leader_lines: bool?, ?separator: String?, ?labels: Array[Elements::ChartDataLabel | Hash[Symbol, untyped]]?, ?leader_lines: (Elements::ChartLines | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(number_format: nil, position: nil, show_legend_key: nil, show_value: nil, show_category_name: nil, show_series_name: nil, show_percent: nil, show_bubble_size: nil, show_leader_lines: nil, separator: nil, labels: nil, leader_lines: nil, line: nil, fill: nil, font: nil)
        hold_given(
          number_format: number_format, position: position, show_legend_key: show_legend_key, show_value: show_value,
          show_category_name: show_category_name, show_series_name: show_series_name, show_percent: show_percent,
          show_bubble_size: show_bubble_size, show_leader_lines: show_leader_lines, separator: separator,
          labels: labels, leader_lines: leader_lines, line: line, fill: fill, font: font
        )
      end

      # Returns whether a label has the key of the legend.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_legend_key?
        @show_legend_key ? true : false
      end

      # Returns whether a label has the value.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_value?
        @show_value ? true : false
      end

      # Returns whether a label has the category.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_category_name?
        @show_category_name ? true : false
      end

      # Returns whether a label has the name of the series.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_series_name?
        @show_series_name ? true : false
      end

      # Returns whether a label has the share of the value in percent.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_percent?
        @show_percent ? true : false
      end

      # Returns whether a label has the size of the bubble.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_bubble_size?
        @show_bubble_size ? true : false
      end

      # Returns whether lines lead from the labels to the slices of a pie.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_leader_lines?
        @show_leader_lines ? true : false
      end
    end

    # The label of a trendline (<c:trendlineLbl>).
    #
    # @api public
    class ChartTrendlineLabel
      include MetadataRecord
      include ChartRecord

      PART = :trendline_label
      PLACE = %i[trendline_label].freeze
      private_constant :PART, :PLACE

      value_attributes :text, :number_format, :layout, :line, :fill, :font

      # Text in place of the equation and the R-squared value, or nil.
      attr_reader :text #: String?
      # Number format, or nil.
      attr_reader :number_format #: Elements::ChartNumberFormat?
      # Manual layout, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param text [String, nil] Text in place of the equation and the R-squared value.
      # @param number_format [Elements::ChartNumberFormat, Hash, String, nil] Number format, or its code.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?text: String?, ?number_format: (Elements::ChartNumberFormat | Hash[Symbol, untyped] | String)?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(text: nil, number_format: nil, layout: nil, line: nil, fill: nil, font: nil)
        hold_given(text: text, number_format: number_format, layout: layout, line: line, fill: fill, font: font)
      end
    end

    # A trendline of a series (<c:trendline>).
    #
    # @example
    #   trendline = Elements::ChartTrendline.new(type: :moving_average, period: 3)
    #   trendline.period  #=> 3
    #
    # @api public
    class ChartTrendline
      include MetadataRecord
      include ChartRecord

      PART = :trendline
      PLACE = %i[trendlines].freeze
      private_constant :PART, :PLACE

      value_attributes(
        :name, :type, :order, :period, :forward, :backward, :intercept, :display_r_squared, :display_equation,
        :label, :line
      )

      # Name in the legend, or nil.
      attr_reader :name #: String?
      # Type, such as +:moving_average+ or +:polynomial+, or nil.
      attr_reader :type #: (Symbol | String)?
      # Order of a polynomial, or nil.
      attr_reader :order #: Integer?
      # Number of points of a moving average, or nil.
      attr_reader :period #: Integer?
      # How far the line goes on after the last point, or nil.
      attr_reader :forward #: Float?
      # How far the line starts before the first point, or nil.
      attr_reader :backward #: Float?
      # Value where the line crosses the value axis, or nil.
      attr_reader :intercept #: Float?
      # Label, or nil.
      attr_reader :label #: Elements::ChartTrendlineLabel?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?

      # @param name [String, nil] Name in the legend.
      # @param type [Symbol, String, nil] Type, such as +:moving_average+ or +:polynomial+.
      # @param order [Integer, nil] Order of a polynomial.
      # @param period [Integer, nil] Number of points of a moving average.
      # @param forward [Numeric, nil] How far the line goes on after the last point.
      # @param backward [Numeric, nil] How far the line starts before the first point.
      # @param intercept [Numeric, nil] Value where the line crosses the value axis.
      # @param display_r_squared [Boolean, nil] Whether the label has the R-squared value.
      # @param display_equation [Boolean, nil] Whether the label has the equation.
      # @param label [Elements::ChartTrendlineLabel, Hash, nil] Label.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?name: String?, ?type: (Symbol | String)?, ?order: Integer?, ?period: Integer?, ?forward: Numeric?, ?backward: Numeric?, ?intercept: Numeric?, ?display_r_squared: bool?, ?display_equation: bool?, ?label: (Elements::ChartTrendlineLabel | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?) -> void
      def initialize(name: nil, type: nil, order: nil, period: nil, forward: nil, backward: nil, intercept: nil, display_r_squared: nil, display_equation: nil, label: nil, line: nil)
        hold_given(
          name: name, type: type, order: order, period: period, forward: forward, backward: backward,
          intercept: intercept, display_r_squared: display_r_squared, display_equation: display_equation,
          label: label, line: line
        )
      end

      # Returns whether the label has the R-squared value.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_r_squared?
        @display_r_squared ? true : false
      end

      # Returns whether the label has the equation.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def display_equation?
        @display_equation ? true : false
      end
    end

    # The error bars of a series (<c:errBars>).
    #
    # @example
    #   bars = Elements::ChartErrorBars.new(direction: :y, value_type: :percentage, value: 5)
    #   bars.value  #=> 5.0
    #
    # @api public
    class ChartErrorBars
      include MetadataRecord
      include ChartRecord

      PART = :error_bars
      PLACE = %i[error_bars].freeze
      private_constant :PART, :PLACE

      value_attributes :direction, :bar_type, :value_type, :value, :no_end_cap, :plus, :minus, :line, :fill

      # Direction (+:x+ or +:y+), or nil.
      attr_reader :direction #: (Symbol | String)?
      # Ends that are drawn (+:both+, +:plus+, or +:minus+), or nil.
      attr_reader :bar_type #: (Symbol | String)?
      # What the amount is, such as +:fixed_value+ or +:custom+, or nil.
      attr_reader :value_type #: (Symbol | String)?
      # Amount, or nil.
      attr_reader :value #: Float?
      # Reference to the amounts in the direction of larger values, for the type +:custom+, or nil.
      attr_reader :plus #: String?
      # Reference to the amounts in the direction of smaller values, for the type +:custom+, or nil.
      attr_reader :minus #: String?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param direction [Symbol, String, nil] Direction (+:x+ or +:y+).
      # @param bar_type [Symbol, String, nil] Ends that are drawn (+:both+, +:plus+, or +:minus+).
      # @param value_type [Symbol, String, nil] What the amount is, such as +:fixed_value+ or +:custom+.
      # @param value [Numeric, nil] Amount.
      # @param no_end_cap [Boolean, nil] Whether the bars have no cap.
      # @param plus [String, nil] Reference to the amounts in the direction of larger values, for the type +:custom+.
      # @param minus [String, nil] Reference to the amounts in the direction of smaller values, for the type +:custom+.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?direction: (Symbol | String)?, ?bar_type: (Symbol | String)?, ?value_type: (Symbol | String)?, ?value: Numeric?, ?no_end_cap: bool?, ?plus: String?, ?minus: String?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(direction: nil, bar_type: nil, value_type: nil, value: nil, no_end_cap: nil, plus: nil, minus: nil, line: nil, fill: nil)
        hold_given(
          direction: direction, bar_type: bar_type, value_type: value_type, value: value, no_end_cap: no_end_cap,
          plus: plus, minus: minus, line: line, fill: fill
        )
      end

      # Returns whether the bars have no cap.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_end_cap?
        @no_end_cap ? true : false
      end
    end

    # A series of a chart (<c:ser>).
    #
    # @example
    #   series = Elements::ChartSeries.new(name: "Sales", values: "Sheet1!$B$2:$B$5", line: { color: "FF0000", width: 1.5 })
    #   series.line.width  #=> 1.5
    #
    # @api public
    class ChartSeries
      include MetadataRecord
      include ChartRecord

      PART = :series
      PLACE = %i[series].freeze
      private_constant :PART, :PLACE

      value_attributes(
        :name, :categories, :values, :bubble_sizes, :category_ref_type, :type, :grouping, :order, :smooth, :shape,
        :invert_if_negative, :explosion, :secondary_axis, :marker, :data_points, :data_labels, :trendlines,
        :error_bars, :categories_cache, :values_cache, :name_cache, :bubble_sizes_cache, :line, :fill
      )
      value_lists :data_points, :trendlines, :error_bars

      # Text, or reference to the cell with the name, or nil.
      attr_reader :name #: String?
      # Reference to the cells of the categories, or of the x values of a scatter chart, or nil.
      attr_reader :categories #: String?
      # Reference to the cells of the values, or nil.
      attr_reader :values #: String?
      # Reference to the cells with the sizes of the bubbles, or nil.
      attr_reader :bubble_sizes #: String?
      # +:number+ for categories that are numbers, or nil for texts.
      attr_reader :category_ref_type #: (Symbol | String)?
      # Type of the series in a combination chart, or nil.
      attr_reader :type #: (Symbol | String)?
      # Grouping of the series if it differs from that of the chart, or nil.
      attr_reader :grouping #: (Symbol | String)?
      # 0-based place among the series, or nil for that in the Array.
      attr_reader :order #: Integer?
      # Shape of the bars of a 3-D chart, such as +:cylinder+, or nil.
      attr_reader :shape #: (Symbol | String)?
      # How far the slices are moved out, in percent of the radius, or nil.
      attr_reader :explosion #: Integer?
      # Marker, or nil.
      attr_reader :marker #: Elements::ChartMarker?
      # Points that are drawn in their own way.
      attr_reader :data_points #: Array[Elements::ChartDataPoint]
      # Trendlines.
      attr_reader :trendlines #: Array[Elements::ChartTrendline]
      # Error bars.
      attr_reader :error_bars #: Array[Elements::ChartErrorBars]
      # Texts of the cells of the categories, by their place, or nil if the file has no copy of them.
      attr_reader :categories_cache #: Array[String?]?
      # Numbers of the cells of the values, by their place, or nil if the file has no copy of them. A cell with an error has its text, such as "#N/A".
      attr_reader :values_cache #: Array[(Numeric | String)?]?
      # Texts of the cells with the name, by their place, or nil if the file has no copy of them.
      attr_reader :name_cache #: Array[String?]?
      # Numbers of the cells with the sizes of the bubbles, by their place, or nil if the file has no copy of them.
      attr_reader :bubble_sizes_cache #: Array[(Numeric | String)?]?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param name [String, nil] Text, or reference to the cell with the name.
      # @param categories [String, nil] Reference to the cells of the categories, or of the x values of a scatter chart.
      # @param values [String, nil] Reference to the cells of the values.
      # @param bubble_sizes [String, nil] Reference to the cells with the sizes of the bubbles.
      # @param category_ref_type [Symbol, String, nil] +:number+ for categories that are numbers, or nil for texts.
      # @param type [Symbol, String, nil] Type of the series in a combination chart.
      # @param grouping [Symbol, String, nil] Grouping of the series if it differs from that of the chart.
      # @param order [Integer, nil] 0-based place among the series.
      # @param smooth [Boolean, nil] Whether the line is smooth.
      # @param shape [Symbol, String, nil] Shape of the bars of a 3-D chart, such as +:cylinder+.
      # @param invert_if_negative [Boolean, nil] Whether the colors of a bar below zero are inverted.
      # @param explosion [Integer, nil] How far the slices are moved out, in percent of the radius.
      # @param secondary_axis [Boolean, nil] Whether the series is drawn on the secondary value axis.
      # @param marker [Elements::ChartMarker, Hash, nil] Marker.
      # @param data_points [Array<Elements::ChartDataPoint, Hash>, nil] Points that are drawn in their own way.
      # @param data_labels [Elements::ChartDataLabels, Hash, false, nil] Data labels.
      # @param trendlines [Array<Elements::ChartTrendline, Hash>, nil] Trendlines.
      # @param error_bars [Array<Elements::ChartErrorBars, Hash>, nil] Error bars.
      # @param categories_cache [Array<String, nil>, nil] Texts of the cells of the categories, by their place.
      # @param values_cache [Array<Numeric, String, nil>, nil] Numbers of the cells of the values, by their place.
      # @param name_cache [Array<String, nil>, nil] Texts of the cells with the name, by their place.
      # @param bubble_sizes_cache [Array<Numeric, String, nil>, nil] Numbers of the cells with the sizes of the bubbles, by their place.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?name: String?, ?categories: String?, ?values: String?, ?bubble_sizes: String?, ?category_ref_type: (Symbol | String)?, ?type: (Symbol | String)?, ?grouping: (Symbol | String)?, ?order: Integer?, ?smooth: bool?, ?shape: (Symbol | String)?, ?invert_if_negative: bool?, ?explosion: Integer?, ?secondary_axis: bool?, ?marker: (Elements::ChartMarker | Hash[Symbol, untyped])?, ?data_points: Array[Elements::ChartDataPoint | Hash[Symbol, untyped]]?, ?data_labels: (Elements::ChartDataLabels | Hash[Symbol, untyped] | false)?, ?trendlines: (Array[Elements::ChartTrendline | Hash[Symbol, untyped]] | Elements::ChartTrendline | Hash[Symbol, untyped])?, ?error_bars: (Array[Elements::ChartErrorBars | Hash[Symbol, untyped]] | Elements::ChartErrorBars | Hash[Symbol, untyped])?, ?categories_cache: Array[(String | Numeric)?]?, ?values_cache: Array[(String | Numeric)?]?, ?name_cache: Array[(String | Numeric)?]?, ?bubble_sizes_cache: Array[(String | Numeric)?]?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(name: nil, categories: nil, values: nil, bubble_sizes: nil, category_ref_type: nil, type: nil, grouping: nil, order: nil, smooth: nil, shape: nil, invert_if_negative: nil, explosion: nil, secondary_axis: nil, marker: nil, data_points: nil, data_labels: nil, trendlines: nil, error_bars: nil, categories_cache: nil, values_cache: nil, name_cache: nil, bubble_sizes_cache: nil, line: nil, fill: nil)
        hold_given(
          name: name, categories: categories, values: values, bubble_sizes: bubble_sizes,
          category_ref_type: category_ref_type, type: type, grouping: grouping, order: order, smooth: smooth,
          shape: shape, invert_if_negative: invert_if_negative, explosion: explosion, secondary_axis: secondary_axis,
          marker: marker, data_points: data_points, data_labels: data_labels, trendlines: trendlines,
          error_bars: error_bars, categories_cache: categories_cache, values_cache: values_cache,
          name_cache: name_cache, bubble_sizes_cache: bubble_sizes_cache, line: line, fill: fill
        )
      end

      # Returns whether the line is smooth.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def smooth?
        @smooth ? true : false
      end

      # Returns whether the colors of a bar below zero are inverted.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def invert_if_negative?
        @invert_if_negative ? true : false
      end

      # Returns whether the series is drawn on the secondary value axis.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def secondary_axis?
        @secondary_axis ? true : false
      end

      # Returns the data labels, or nil for a series without its own. A series that was made with
      # <tt>data_labels: false</tt> returns nil too, and does not show those of the chart; {#to_h} has the false.
      #
      # @return [Elements::ChartDataLabels, nil]
      # @api public
      #: () -> Elements::ChartDataLabels?
      def data_labels
        @data_labels || nil
      end
    end

    # The title of a chart or of an axis (<c:title>).
    #
    # @example
    #   title = Elements::ChartTitle.new(text: "Sales", font: { size: 14, bold: true })
    #   title.font.size  #=> 14.0
    #
    # @api public
    class ChartTitle
      include MetadataRecord
      include ChartRecord

      PART = :title
      PLACE = %i[title].freeze
      private_constant :PART, :PLACE

      value_attributes :text, :rotation, :overlay, :layout, :line, :fill, :font

      # Text, or nil for the one that Excel makes from the data, such as the name of the only series.
      attr_reader :text #: String?
      # Rotation of the text in degrees, or nil.
      attr_reader :rotation #: Float?
      # Manual layout, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param text [String, nil] Text, or nil for the one that Excel makes from the data.
      # @param rotation [Numeric, nil] Rotation of the text in degrees.
      # @param overlay [Boolean, nil] Whether the title of a chart overlaps the plot area.
      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?text: String?, ?rotation: Numeric?, ?overlay: bool?, ?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(text: nil, rotation: nil, overlay: nil, layout: nil, line: nil, fill: nil, font: nil)
        hold_given(
          text: text, rotation: rotation, overlay: overlay, layout: layout, line: line, fill: fill, font: font
        )
      end

      # Returns whether the title of a chart overlaps the plot area.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def overlay?
        @overlay ? true : false
      end
    end

    # The label of the display units of an axis (<c:dispUnitsLbl>).
    #
    # @api public
    class ChartDisplayUnitsLabel
      include MetadataRecord
      include ChartRecord

      PART = :display_units_label
      PLACE = %i[display_units_label].freeze
      private_constant :PART, :PLACE

      value_attributes :line, :fill, :font

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(line: nil, fill: nil, font: nil)
        hold_given(line: line, fill: fill, font: font)
      end
    end

    # The units in which a value axis shows its values (<c:dispUnits>).
    #
    # @example
    #   units = Elements::ChartDisplayUnits.new(built_in_unit: :thousands, label: {})
    #   units.built_in_unit  #=> :thousands
    #
    # @api public
    class ChartDisplayUnits
      include MetadataRecord
      include ChartRecord

      PART = :display_units
      PLACE = %i[display_units].freeze
      private_constant :PART, :PLACE

      value_attributes :built_in_unit, :custom_unit, :label

      # Unit with a name, such as +:thousands+, or nil.
      attr_reader :built_in_unit #: (Symbol | String)?
      # Number that the values are divided by, or nil.
      attr_reader :custom_unit #: Float?
      # Label that names the unit, or nil.
      attr_reader :label #: Elements::ChartDisplayUnitsLabel?

      # @param built_in_unit [Symbol, String, nil] Unit with a name, such as +:thousands+.
      # @param custom_unit [Numeric, nil] Number that the values are divided by.
      # @param label [Elements::ChartDisplayUnitsLabel, Hash, nil] Label that names the unit.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?built_in_unit: (Symbol | String)?, ?custom_unit: Numeric?, ?label: (Elements::ChartDisplayUnitsLabel | Hash[Symbol, untyped])?) -> void
      def initialize(built_in_unit: nil, custom_unit: nil, label: nil)
        hold_given(built_in_unit: built_in_unit, custom_unit: custom_unit, label: label)
      end
    end

    # An axis of a chart. The category axis, the value axes, and the series axis have the same class, and each takes the
    # attributes that it has in a file. The category axis of a scatter or bubble chart is an axis of values.
    #
    # @example
    #   axis = Elements::ChartAxis.new(title: "Amount", min: 0, max: 100, major_gridlines: { line: { color: "D9D9D9" } })
    #   axis.title.text  #=> "Amount"
    #   axis.max         #=> 100.0
    #
    # @api public
    class ChartAxis
      include MetadataRecord
      include ChartRecord

      PART = :axis
      PLACE = %i[axis].freeze
      private_constant :PART, :PLACE

      value_attributes(
        :title, :number_format, :position, :min, :max, :label_rotation, :orientation, :delete, :major_tick_mark,
        :minor_tick_mark, :tick_label_position, :crosses, :crosses_at, :log_base, :major_unit, :minor_unit,
        :major_gridlines, :minor_gridlines, :auto, :label_alignment, :label_offset, :tick_label_skip,
        :tick_mark_skip, :no_multi_level_labels, :type, :base_time_unit, :major_time_unit, :minor_time_unit,
        :cross_between, :display_units, :line, :fill, :font
      )

      # Title, or nil.
      attr_reader :title #: Elements::ChartTitle?
      # Number format, or nil.
      attr_reader :number_format #: Elements::ChartNumberFormat?
      # Side of the plot area (+:bottom+, +:left+, +:right+, +:top+), or nil.
      attr_reader :position #: (Symbol | String)?
      # Smallest value, or nil for the one that Excel chooses.
      attr_reader :min #: Float?
      # Largest value, or nil for the one that Excel chooses.
      attr_reader :max #: Float?
      # Rotation of the labels in degrees, or nil.
      attr_reader :label_rotation #: Float?
      # Direction (+:min_max+ or +:max_min+), or nil.
      attr_reader :orientation #: (Symbol | String)?
      # Marks at the major units (+:cross+, +:in+, +:none+, +:out+), or nil.
      attr_reader :major_tick_mark #: (Symbol | String)?
      # Marks at the minor units, or nil.
      attr_reader :minor_tick_mark #: (Symbol | String)?
      # Place of the labels (+:high+, +:low+, +:next_to+, +:none+), or nil.
      attr_reader :tick_label_position #: (Symbol | String)?
      # Where the axis crosses the other one (+:auto_zero+, +:max+, +:min+), or nil.
      attr_reader :crosses #: (Symbol | String)?
      # Value of the other axis at which this one crosses it, or nil.
      attr_reader :crosses_at #: Float?
      # Base of a logarithmic scale, or nil.
      attr_reader :log_base #: Float?
      # Distance of the major units, or nil.
      attr_reader :major_unit #: Float?
      # Distance of the minor units, or nil.
      attr_reader :minor_unit #: Float?
      # Gridlines at the major units, or nil for an axis without them.
      attr_reader :major_gridlines #: Elements::ChartLines?
      # Gridlines at the minor units, or nil for an axis without them.
      attr_reader :minor_gridlines #: Elements::ChartLines?
      # Alignment of the labels of the categories, or nil.
      attr_reader :label_alignment #: (Symbol | String)?
      # Distance of the labels from the axis in percent, or nil.
      attr_reader :label_offset #: Integer?
      # Every how many categories there is a label, or nil.
      attr_reader :tick_label_skip #: Integer?
      # Every how many categories there is a mark, or nil.
      attr_reader :tick_mark_skip #: Integer?
      # +:date+ for a category axis of dates, or nil.
      attr_reader :type #: Symbol?
      # Smallest unit of an axis of dates (+:days+, +:months+, +:years+), or nil.
      attr_reader :base_time_unit #: (Symbol | String)?
      # Unit of +major_unit+ on an axis of dates, or nil.
      attr_reader :major_time_unit #: (Symbol | String)?
      # Unit of +minor_unit+ on an axis of dates, or nil.
      attr_reader :minor_time_unit #: (Symbol | String)?
      # Whether a value axis crosses between the categories (+:between+) or at one (+:mid_category+), or nil.
      attr_reader :cross_between #: (Symbol | String)?
      # Units in which a value axis shows its values, or nil.
      attr_reader :display_units #: Elements::ChartDisplayUnits?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param title [Elements::ChartTitle, Hash, String, nil] Title.
      # @param number_format [Elements::ChartNumberFormat, Hash, String, nil] Number format, or its code.
      # @param position [Symbol, String, nil] Side of the plot area (+:bottom+, +:left+, +:right+, +:top+).
      # @param min [Numeric, nil] Smallest value.
      # @param max [Numeric, nil] Largest value.
      # @param label_rotation [Numeric, nil] Rotation of the labels in degrees.
      # @param orientation [Symbol, String, nil] Direction (+:min_max+ or +:max_min+).
      # @param delete [Boolean, nil] Whether the axis is not shown.
      # @param major_tick_mark [Symbol, String, nil] Marks at the major units (+:cross+, +:in+, +:none+, +:out+).
      # @param minor_tick_mark [Symbol, String, nil] Marks at the minor units.
      # @param tick_label_position [Symbol, String, nil] Place of the labels (+:high+, +:low+, +:next_to+, +:none+).
      # @param crosses [Symbol, String, nil] Where the axis crosses the other one (+:auto_zero+, +:max+, +:min+).
      # @param crosses_at [Numeric, nil] Value of the other axis at which this one crosses it.
      # @param log_base [Numeric, nil] Base of a logarithmic scale.
      # @param major_unit [Numeric, nil] Distance of the major units.
      # @param minor_unit [Numeric, nil] Distance of the minor units.
      # @param major_gridlines [Elements::ChartLines, Hash, Boolean, nil] Gridlines at the major units.
      # @param minor_gridlines [Elements::ChartLines, Hash, Boolean, nil] Gridlines at the minor units.
      # @param auto [Boolean, nil] Whether Excel decides if the categories are dates.
      # @param label_alignment [Symbol, String, nil] Alignment of the labels of the categories.
      # @param label_offset [Integer, nil] Distance of the labels from the axis in percent.
      # @param tick_label_skip [Integer, nil] Every how many categories there is a label.
      # @param tick_mark_skip [Integer, nil] Every how many categories there is a mark.
      # @param no_multi_level_labels [Boolean, nil] Whether the labels of more than one level are drawn in one.
      # @param type [Symbol, nil] +:date+ for a category axis of dates.
      # @param base_time_unit [Symbol, String, nil] Smallest unit of an axis of dates (+:days+, +:months+, +:years+).
      # @param major_time_unit [Symbol, String, nil] Unit of +major_unit+ on an axis of dates.
      # @param minor_time_unit [Symbol, String, nil] Unit of +minor_unit+ on an axis of dates.
      # @param cross_between [Symbol, String, nil] Whether a value axis crosses between the categories (+:between+) or at one (+:mid_category+).
      # @param display_units [Elements::ChartDisplayUnits, Hash, Symbol, nil] Units in which a value axis shows its values.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?title: (Elements::ChartTitle | Hash[Symbol, untyped] | String | Symbol)?, ?number_format: (Elements::ChartNumberFormat | Hash[Symbol, untyped] | String)?, ?position: (Symbol | String)?, ?min: Numeric?, ?max: Numeric?, ?label_rotation: Numeric?, ?orientation: (Symbol | String)?, ?delete: bool?, ?major_tick_mark: (Symbol | String)?, ?minor_tick_mark: (Symbol | String)?, ?tick_label_position: (Symbol | String)?, ?crosses: (Symbol | String)?, ?crosses_at: Numeric?, ?log_base: Numeric?, ?major_unit: Numeric?, ?minor_unit: Numeric?, ?major_gridlines: (Elements::ChartLines | Hash[Symbol, untyped] | bool)?, ?minor_gridlines: (Elements::ChartLines | Hash[Symbol, untyped] | bool)?, ?auto: bool?, ?label_alignment: (Symbol | String)?, ?label_offset: Integer?, ?tick_label_skip: Integer?, ?tick_mark_skip: Integer?, ?no_multi_level_labels: bool?, ?type: Symbol?, ?base_time_unit: (Symbol | String)?, ?major_time_unit: (Symbol | String)?, ?minor_time_unit: (Symbol | String)?, ?cross_between: (Symbol | String)?, ?display_units: (Elements::ChartDisplayUnits | Hash[Symbol, untyped] | String | Symbol)?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(title: nil, number_format: nil, position: nil, min: nil, max: nil, label_rotation: nil, orientation: nil, delete: nil, major_tick_mark: nil, minor_tick_mark: nil, tick_label_position: nil, crosses: nil, crosses_at: nil, log_base: nil, major_unit: nil, minor_unit: nil, major_gridlines: nil, minor_gridlines: nil, auto: nil, label_alignment: nil, label_offset: nil, tick_label_skip: nil, tick_mark_skip: nil, no_multi_level_labels: nil, type: nil, base_time_unit: nil, major_time_unit: nil, minor_time_unit: nil, cross_between: nil, display_units: nil, line: nil, fill: nil, font: nil)
        hold_given(
          title: title, number_format: number_format, position: position, min: min, max: max,
          label_rotation: label_rotation, orientation: orientation, delete: delete, major_tick_mark: major_tick_mark,
          minor_tick_mark: minor_tick_mark, tick_label_position: tick_label_position, crosses: crosses,
          crosses_at: crosses_at, log_base: log_base, major_unit: major_unit, minor_unit: minor_unit,
          major_gridlines: major_gridlines, minor_gridlines: minor_gridlines, auto: auto,
          label_alignment: label_alignment, label_offset: label_offset, tick_label_skip: tick_label_skip,
          tick_mark_skip: tick_mark_skip, no_multi_level_labels: no_multi_level_labels, type: type,
          base_time_unit: base_time_unit, major_time_unit: major_time_unit, minor_time_unit: minor_time_unit,
          cross_between: cross_between, display_units: display_units, line: line, fill: fill, font: font
        )
      end

      # Returns whether the axis is not shown.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def delete?
        @delete ? true : false
      end

      # Returns whether Excel decides if the categories are dates.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def auto?
        @auto ? true : false
      end

      # Returns whether the labels of more than one level are drawn in one.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_multi_level_labels?
        @no_multi_level_labels ? true : false
      end
    end

    # The area in which a chart draws its series and axes (<c:plotArea>).
    #
    # @example
    #   area = Elements::ChartPlotArea.new(fill: { none: true }, layout: { x: 0.1, width: 0.8 })
    #   area.fill.none?  #=> true
    #
    # @api public
    class ChartPlotArea
      include MetadataRecord
      include ChartRecord

      PART = :plot_area
      PLACE = %i[plot_area].freeze
      private_constant :PART, :PLACE

      value_attributes :layout, :line, :fill

      # Manual layout, or nil.
      attr_reader :layout #: Elements::ChartLayout?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param layout [Elements::ChartLayout, Hash, nil] Manual layout.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?layout: (Elements::ChartLayout | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(layout: nil, line: nil, fill: nil)
        hold_given(layout: layout, line: line, fill: fill)
      end
    end

    # The whole area of a chart, behind its title, its legend, and its plot area (<c:chartSpace>).
    #
    # @api public
    class ChartSpace
      include MetadataRecord
      include ChartRecord

      PART = :chart_space
      PLACE = %i[chart_space].freeze
      private_constant :PART, :PLACE

      value_attributes :line, :fill, :font

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of every text of the chart that has none of its own, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of every text of the chart that has none of its own.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(line: nil, fill: nil, font: nil)
        hold_given(line: line, fill: fill, font: font)
      end
    end

    # The table of the values under a chart (<c:dTable>).
    #
    # @api public
    class ChartDataTable
      include MetadataRecord
      include ChartRecord

      PART = :data_table
      PLACE = %i[data_table].freeze
      private_constant :PART, :PLACE

      value_attributes :show_horizontal_border, :show_vertical_border, :show_outline, :show_keys, :line, :fill, :font

      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param show_horizontal_border [Boolean, nil] Whether the table has lines between its rows.
      # @param show_vertical_border [Boolean, nil] Whether the table has lines between its columns.
      # @param show_outline [Boolean, nil] Whether the table has a border.
      # @param show_keys [Boolean, nil] Whether the table has the keys of the legend.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?show_horizontal_border: bool?, ?show_vertical_border: bool?, ?show_outline: bool?, ?show_keys: bool?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?, ?font: (Elements::DrawingFont | Hash[Symbol, untyped])?) -> void
      def initialize(show_horizontal_border: nil, show_vertical_border: nil, show_outline: nil, show_keys: nil, line: nil, fill: nil, font: nil)
        hold_given(
          show_horizontal_border: show_horizontal_border, show_vertical_border: show_vertical_border,
          show_outline: show_outline, show_keys: show_keys, line: line, fill: fill, font: font
        )
      end

      # Returns whether the table has lines between its rows.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_horizontal_border?
        @show_horizontal_border ? true : false
      end

      # Returns whether the table has lines between its columns.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_vertical_border?
        @show_vertical_border ? true : false
      end

      # Returns whether the table has a border.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_outline?
        @show_outline ? true : false
      end

      # Returns whether the table has the keys of the legend.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_keys?
        @show_keys ? true : false
      end
    end

    # The look of a series, or of a part of it, in a chart of a pivot table (<c:pivotFmt>).
    #
    # @api public
    class ChartPivotFormat
      include MetadataRecord
      include ChartRecord

      PART = :pivot_format
      PLACE = %i[pivot_formats].freeze
      private_constant :PART, :PLACE

      value_attributes :index, :marker, :line, :fill

      # Index of the format, or nil.
      attr_reader :index #: Integer?
      # Marker, or nil.
      attr_reader :marker #: Elements::ChartMarker?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param index [Integer, nil] Index of the format.
      # @param marker [Elements::ChartMarker, Hash, nil] Marker.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?index: Integer?, ?marker: (Elements::ChartMarker | Hash[Symbol, untyped])?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(index: nil, marker: nil, line: nil, fill: nil)
        hold_given(index: index, marker: marker, line: line, fill: fill)
      end
    end

    # The look of one band of values of a surface chart (<c:bandFmt>).
    #
    # @api public
    class ChartBandFormat
      include MetadataRecord
      include ChartRecord

      PART = :band_format
      PLACE = %i[band_formats].freeze
      private_constant :PART, :PLACE

      value_attributes :index, :line, :fill

      # 0-based index of the band, or nil.
      attr_reader :index #: Integer?
      # Line, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Fill, or nil.
      attr_reader :fill #: Elements::DrawingFill?

      # @param index [Integer, nil] 0-based index of the band.
      # @param line [Elements::DrawingLine, Hash, nil] Line.
      # @param fill [Elements::DrawingFill, Hash, nil] Fill.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?index: Integer?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?fill: (Elements::DrawingFill | Hash[Symbol, untyped])?) -> void
      def initialize(index: nil, line: nil, fill: nil)
        hold_given(index: index, line: line, fill: fill)
      end
    end

    # The view of a 3-D chart (<c:view3D>).
    #
    # @example
    #   view = Elements::ChartView3D.new(rotation_x: 15, rotation_y: 20, right_angle_axes: true)
    #   view.right_angle_axes?  #=> true
    #
    # @api public
    class ChartView3D
      include MetadataRecord
      include ChartRecord

      PART = :view_3d
      PLACE = %i[view_3d].freeze
      private_constant :PART, :PLACE

      value_attributes :rotation_x, :rotation_y, :height_percent, :depth_percent, :right_angle_axes, :perspective

      # Rotation about the horizontal axis in degrees, or nil.
      attr_reader :rotation_x #: Integer?
      # Rotation about the vertical axis in degrees, or nil.
      attr_reader :rotation_y #: Integer?
      # Height in percent of the width, or nil.
      attr_reader :height_percent #: Integer?
      # Depth in percent of the width, or nil.
      attr_reader :depth_percent #: Integer?
      # Field of view in degrees, or nil. A file holds half degrees.
      attr_reader :perspective #: Float?

      # @param rotation_x [Integer, nil] Rotation about the horizontal axis in degrees.
      # @param rotation_y [Integer, nil] Rotation about the vertical axis in degrees.
      # @param height_percent [Integer, nil] Height in percent of the width.
      # @param depth_percent [Integer, nil] Depth in percent of the width.
      # @param right_angle_axes [Boolean, nil] Whether the axes are at right angles.
      # @param perspective [Numeric, nil] Field of view in degrees, up to 120.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?rotation_x: Integer?, ?rotation_y: Integer?, ?height_percent: Integer?, ?depth_percent: Integer?, ?right_angle_axes: bool?, ?perspective: Numeric?) -> void
      def initialize(rotation_x: nil, rotation_y: nil, height_percent: nil, depth_percent: nil, right_angle_axes: nil, perspective: nil)
        hold_given(
          rotation_x: rotation_x, rotation_y: rotation_y, height_percent: height_percent,
          depth_percent: depth_percent, right_angle_axes: right_angle_axes, perspective: perspective
        )
      end

      # Returns whether the axes are at right angles.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def right_angle_axes?
        @right_angle_axes ? true : false
      end
    end

    # What a protected sheet lets nobody change of a chart (<c:protection>).
    #
    # @api public
    class ChartProtection
      include MetadataRecord
      include ChartRecord

      PART = :protection
      PLACE = %i[protection].freeze
      private_constant :PART, :PLACE

      value_attributes :chart_object, :data, :formatting, :selection, :user_interface

      # @param chart_object [Boolean, nil] Whether the chart itself is protected.
      # @param data [Boolean, nil] Whether the data is protected.
      # @param formatting [Boolean, nil] Whether the formatting is protected.
      # @param selection [Boolean, nil] Whether the parts of the chart cannot be selected.
      # @param user_interface [Boolean, nil] Whether the user interface is protected.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?chart_object: bool?, ?data: bool?, ?formatting: bool?, ?selection: bool?, ?user_interface: bool?) -> void
      def initialize(chart_object: nil, data: nil, formatting: nil, selection: nil, user_interface: nil)
        hold_given(
          chart_object: chart_object, data: data, formatting: formatting, selection: selection,
          user_interface: user_interface
        )
      end

      # Returns whether the chart itself is protected.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def chart_object?
        @chart_object ? true : false
      end

      # Returns whether the data is protected.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def data?
        @data ? true : false
      end

      # Returns whether the formatting is protected.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def formatting?
        @formatting ? true : false
      end

      # Returns whether the parts of the chart cannot be selected.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def selection?
        @selection ? true : false
      end

      # Returns whether the user interface is protected.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def user_interface?
        @user_interface ? true : false
      end
    end

    # How a chart is printed by itself (<c:printSettings>). The parts are those of a sheet; a chart takes the texts of the
    # header and the footer, the six margins, and the size, the orientation, and the resolution of the paper.
    #
    # @example
    #   settings = Elements::ChartPrintSettings.new(page_setup: { orientation: :landscape })
    #   settings.page_setup.orientation  #=> :landscape
    #
    # @api public
    class ChartPrintSettings
      include MetadataRecord
      include ChartRecord

      PART = :print_settings
      PLACE = %i[print_settings].freeze
      private_constant :PART, :PLACE

      value_attributes :header_footer, :page_margins, :page_setup

      # Header and footer, or nil.
      attr_reader :header_footer #: Elements::HeaderFooter?
      # Margins in inches, or nil.
      attr_reader :page_margins #: Elements::PageMargins?
      # Paper, orientation, and resolution, or nil.
      attr_reader :page_setup #: Elements::PageSetup?

      # @param header_footer [Elements::HeaderFooter, Hash, nil] Header and footer.
      # @param page_margins [Elements::PageMargins, Hash, nil] Margins in inches.
      # @param page_setup [Elements::PageSetup, Hash, nil] Paper, orientation, and resolution.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?header_footer: (Elements::HeaderFooter | Hash[Symbol, untyped])?, ?page_margins: (Elements::PageMargins | Hash[Symbol, untyped])?, ?page_setup: (Elements::PageSetup | Hash[Symbol, untyped])?) -> void
      def initialize(header_footer: nil, page_margins: nil, page_setup: nil)
        hold_given(header_footer: header_footer, page_margins: page_margins, page_setup: page_setup)
      end
    end

    # Drawing chart entry (<c:chart>). A chart of a workbook has the parts that its file has: what +chart+ was not given and is
    # written with a default, such as the position of the legend, is there too.
    #
    # @example
    #   workbook = Xlsxrb.build do |w|
    #     w.sheet("S") { |s| s.chart(:column, title: "Sales", series: [{ values: "S!$B$2:$B$5" }]) }
    #   end
    #   chart = workbook.sheets.first.charts.first
    #   chart.type                   #=> :bar
    #   chart.bar_direction          #=> :column
    #   chart.title.text             #=> "Sales"
    #   chart.category_axis.delete?  #=> false
    #   chart.with(value_axis: chart.value_axis.with(max: 100)).value_axis.max  #=> 100.0
    #
    # @api public
    class Chart
      include MetadataRecord
      include ChartRecord

      PART = :chart
      PLACE = EMPTY_ARRAY
      private_constant :PART, :PLACE

      # The attributes that a chart had with the names of its file, and what gives them.
      REMOVED_KEYWORDS = {
        anchor: "use :from_column, :from_row, :to_column, :to_row", from: "use :from_column, :from_row", to: "use :to_column, :to_row",
        r_id: "internal relationship ID is no longer a public attribute", target: "internal part path is no longer a public attribute"
      }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :type, :name, :description, :title, :auto_title_deleted, :series, :legend, :data_labels, :category_axis,
        :value_axis, :secondary_value_axis, :series_axis, :plot_area, :chart_space, :data_table, :floor, :side_wall,
        :back_wall, :drop_lines, :high_low_lines, :series_lines, :up_down_bars, :pivot_formats, :band_formats,
        :view_3d, :protection, :print_settings, :grouping, :bar_direction, :gap_width, :gap_depth, :overlap,
        :vary_colors, :smooth, :marker, :scatter_style, :radar_style, :bar_shape, :bubble_3d, :bubble_scale,
        :show_negative_bubbles, :size_represents, :wireframe, :first_slice_angle, :hole_size, :of_pie_type,
        :split_type, :split_position, :custom_split, :second_pie_size, :style, :rounded_corners, :plot_visible_only,
        :display_blanks_as, :show_data_labels_over_max, :from_column, :from_row, :to_column, :to_row,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset, :width_emu, :height_emu, :edit_as,
        :frame_title, :frame_macro, :frame_hidden, :frame_no_group, :published, :locks_with_sheet,
        :prints_with_sheet
      )
      value_lists :series, :pivot_formats, :band_formats, :custom_split

      # Type (+:bar+, +:column+, +:line+, +:pie+, +:combo+, ...), or nil.
      attr_reader :type #: (Symbol | String)?
      # Name of the chart object, or nil.
      attr_reader :name #: String?
      # Alternative text of the chart, or nil.
      attr_reader :description #: String?
      # Title, or nil.
      attr_reader :title #: Elements::ChartTitle?
      # Series. A chart that is written without one has an empty series in the file.
      attr_reader :series #: Array[Elements::ChartSeries]
      # Data labels of the series that have none of their own, or nil.
      attr_reader :data_labels #: Elements::ChartDataLabels?
      # Category axis, or the horizontal axis of a scatter or bubble chart, or nil.
      attr_reader :category_axis #: Elements::ChartAxis?
      # Value axis, or nil.
      attr_reader :value_axis #: Elements::ChartAxis?
      # Value axis of the series with +secondary_axis+, or nil.
      attr_reader :secondary_value_axis #: Elements::ChartAxis?
      # Axis of the depth of a 3-D or a surface chart, or nil.
      attr_reader :series_axis #: Elements::ChartAxis?
      # Plot area, or nil.
      attr_reader :plot_area #: Elements::ChartPlotArea?
      # Area behind the whole chart, or nil.
      attr_reader :chart_space #: Elements::ChartSpace?
      # Table of the values under the chart, or nil.
      attr_reader :data_table #: Elements::ChartDataTable?
      # Floor of a 3-D chart, or nil.
      attr_reader :floor #: Elements::ChartWall?
      # Side wall of a 3-D chart, or nil.
      attr_reader :side_wall #: Elements::ChartWall?
      # Back wall of a 3-D chart, or nil.
      attr_reader :back_wall #: Elements::ChartWall?
      # Lines from the points to the category axis, or nil.
      attr_reader :drop_lines #: Elements::ChartLines?
      # Lines between the highest and the lowest point of a category, or nil.
      attr_reader :high_low_lines #: Elements::ChartLines?
      # Lines between the series of stacked bars, or to the second part of a pie, or nil.
      attr_reader :series_lines #: Elements::ChartLines?
      # Bars between the first and the last series, or nil.
      attr_reader :up_down_bars #: Elements::ChartUpDownBars?
      # Formats of a chart of a pivot table.
      attr_reader :pivot_formats #: Array[Elements::ChartPivotFormat]
      # Formats of the bands of a surface chart.
      attr_reader :band_formats #: Array[Elements::ChartBandFormat]
      # View of a 3-D chart, or nil.
      attr_reader :view_3d #: Elements::ChartView3D?
      # What a protected sheet protects of the chart, or nil.
      attr_reader :protection #: Elements::ChartProtection?
      # How the chart is printed by itself, or nil.
      attr_reader :print_settings #: Elements::ChartPrintSettings?
      # Grouping of the series (+:clustered+, +:stacked+, +:percent_stacked+, +:standard+), or nil.
      attr_reader :grouping #: (Symbol | String)?
      # Direction of the bars (+:bar+ or +:column+), or nil.
      attr_reader :bar_direction #: (Symbol | String)?
      # Space between the bars of two categories in percent of the width of a bar, or nil.
      attr_reader :gap_width #: Integer?
      # Space between the series of a 3-D chart in percent of the depth, or nil.
      attr_reader :gap_depth #: Integer?
      # Overlap of the bars of a category in percent, or nil.
      attr_reader :overlap #: Integer?
      # Style of a scatter chart, such as +:line_marker+, or nil.
      attr_reader :scatter_style #: (Symbol | String)?
      # Style of a radar chart, such as +:filled+, or nil.
      attr_reader :radar_style #: (Symbol | String)?
      # Shape of the bars of a 3-D chart, such as +:cylinder+, or nil.
      attr_reader :bar_shape #: (Symbol | String)?
      # Size of the bubbles in percent, or nil.
      attr_reader :bubble_scale #: Integer?
      # What the size of a bubble gives (+:area+ or +:width+), or nil.
      attr_reader :size_represents #: (Symbol | String)?
      # Angle of the first slice of a pie in degrees, or nil.
      attr_reader :first_slice_angle #: Integer?
      # Size of the hole of a doughnut in percent, or nil.
      attr_reader :hole_size #: Integer?
      # What a pie of pie has as its second part (+:pie+ or +:bar+), or nil.
      attr_reader :of_pie_type #: (Symbol | String)?
      # How the second part of a pie is chosen, or nil.
      attr_reader :split_type #: (Symbol | String)?
      # Limit for the second part of a pie, or nil.
      attr_reader :split_position #: Float?
      # 0-based indexes of the points in the second part of a pie.
      attr_reader :custom_split #: Array[Integer]
      # Size of the second part of a pie in percent of the first, or nil.
      attr_reader :second_pie_size #: Integer?
      # Number of the built-in style, or nil.
      attr_reader :style #: Integer?
      # How an empty cell is drawn (+:gap+, +:zero+, +:span+), or nil.
      attr_reader :display_blanks_as #: (Symbol | String)?
      # 0-based index of the first column of the chart, or nil.
      attr_reader :from_column #: Integer?
      # 0-based index of the first row of the chart, or nil.
      attr_reader :from_row #: Integer?
      # 0-based index of the last column of the chart, or nil for a chart with a size.
      attr_reader :to_column #: Integer?
      # 0-based index of the last row of the chart, or nil for a chart with a size.
      attr_reader :to_row #: Integer?
      # Offset in the first column in points, or nil.
      attr_reader :from_column_offset #: Float?
      # Offset in the first row in points, or nil.
      attr_reader :from_row_offset #: Float?
      # Offset in the last column in points, or nil.
      attr_reader :to_column_offset #: Float?
      # Offset in the last row in points, or nil.
      attr_reader :to_row_offset #: Float?
      # Width in EMUs (English Metric Units) of a chart that has no ending cell, or nil.
      attr_reader :width_emu #: Integer?
      # Height in EMUs of a chart that has no ending cell, or nil.
      attr_reader :height_emu #: Integer?
      # What moves and resizes the chart (+:two_cell+, +:one_cell+, +:absolute+), or nil.
      attr_reader :edit_as #: (Symbol | String)?
      # Title of the alternative text, or nil.
      attr_reader :frame_title #: String?
      # Macro that a click on the chart runs, or nil.
      attr_reader :frame_macro #: String?

      # @param type [Symbol, String, nil] Type (+:bar+, +:column+, +:line+, +:pie+, +:combo+, ...).
      # @param name [String, nil] Name of the chart object.
      # @param description [String, nil] Alternative text of the chart.
      # @param title [Elements::ChartTitle, Hash, String, nil] Title.
      # @param auto_title_deleted [Boolean, nil] Whether a chart without a title has none, where Excel would show the name of the only series.
      # @param series [Array<Elements::ChartSeries, Hash>, nil] Series.
      # @param legend [Elements::ChartLegend, Hash, false, nil] Legend, false for a chart without one, or nil for one at the right.
      # @param data_labels [Elements::ChartDataLabels, Hash, nil] Data labels of the series that have none of their own.
      # @param category_axis [Elements::ChartAxis, Hash, nil] Category axis, or the horizontal axis of a scatter or bubble chart.
      # @param value_axis [Elements::ChartAxis, Hash, nil] Value axis.
      # @param secondary_value_axis [Elements::ChartAxis, Hash, Boolean, nil] Value axis of the series with +secondary_axis+.
      # @param series_axis [Elements::ChartAxis, Hash, nil] Axis of the depth of a 3-D or a surface chart.
      # @param plot_area [Elements::ChartPlotArea, Hash, nil] Plot area.
      # @param chart_space [Elements::ChartSpace, Hash, nil] Area behind the whole chart.
      # @param data_table [Elements::ChartDataTable, Hash, Boolean, nil] Table of the values under the chart.
      # @param floor [Elements::ChartWall, Hash, nil] Floor of a 3-D chart.
      # @param side_wall [Elements::ChartWall, Hash, nil] Side wall of a 3-D chart.
      # @param back_wall [Elements::ChartWall, Hash, nil] Back wall of a 3-D chart.
      # @param drop_lines [Elements::ChartLines, Hash, Boolean, nil] Lines from the points to the category axis.
      # @param high_low_lines [Elements::ChartLines, Hash, Boolean, nil] Lines between the highest and the lowest point of a category.
      # @param series_lines [Elements::ChartLines, Hash, Boolean, nil] Lines between the series of stacked bars, or to the second part of a pie.
      # @param up_down_bars [Elements::ChartUpDownBars, Hash, Boolean, nil] Bars between the first and the last series.
      # @param pivot_formats [Array<Elements::ChartPivotFormat, Hash>, nil] Formats of a chart of a pivot table.
      # @param band_formats [Array<Elements::ChartBandFormat, Hash>, nil] Formats of the bands of a surface chart.
      # @param view_3d [Elements::ChartView3D, Hash, nil] View of a 3-D chart.
      # @param protection [Elements::ChartProtection, Hash, nil] What a protected sheet protects of the chart.
      # @param print_settings [Elements::ChartPrintSettings, Hash, nil] How the chart is printed by itself.
      # @param grouping [Symbol, String, nil] Grouping of the series (+:clustered+, +:stacked+, +:percent_stacked+, +:standard+).
      # @param bar_direction [Symbol, String, nil] Direction of the bars (+:bar+ or +:column+).
      # @param gap_width [Integer, nil] Space between the bars of two categories in percent of the width of a bar.
      # @param gap_depth [Integer, nil] Space between the series of a 3-D chart in percent of the depth.
      # @param overlap [Integer, nil] Overlap of the bars of a category in percent.
      # @param vary_colors [Boolean, nil] Whether the points of the only series have different colors.
      # @param smooth [Boolean, nil] Whether the lines are smooth.
      # @param marker [Boolean, nil] Whether the lines have markers.
      # @param scatter_style [Symbol, String, nil] Style of a scatter chart, such as +:line_marker+.
      # @param radar_style [Symbol, String, nil] Style of a radar chart, such as +:filled+.
      # @param bar_shape [Symbol, String, nil] Shape of the bars of a 3-D chart, such as +:cylinder+.
      # @param bubble_3d [Boolean, nil] Whether the bubbles are drawn as balls.
      # @param bubble_scale [Integer, nil] Size of the bubbles in percent.
      # @param show_negative_bubbles [Boolean, nil] Whether bubbles of a negative size are shown.
      # @param size_represents [Symbol, String, nil] What the size of a bubble gives (+:area+ or +:width+).
      # @param wireframe [Boolean, nil] Whether a surface is drawn as lines without colors.
      # @param first_slice_angle [Integer, nil] Angle of the first slice of a pie in degrees.
      # @param hole_size [Integer, nil] Size of the hole of a doughnut in percent.
      # @param of_pie_type [Symbol, String, nil] What a pie of pie has as its second part (+:pie+ or +:bar+).
      # @param split_type [Symbol, String, nil] How the second part of a pie is chosen.
      # @param split_position [Numeric, nil] Limit for the second part of a pie.
      # @param custom_split [Array[Integer], nil] 0-based indexes of the points in the second part of a pie.
      # @param second_pie_size [Integer, nil] Size of the second part of a pie in percent of the first.
      # @param style [Integer, nil] Number of the built-in style.
      # @param rounded_corners [Boolean, nil] Whether the border of the chart has round corners.
      # @param plot_visible_only [Boolean, nil] Whether the values of hidden rows and columns are left out.
      # @param display_blanks_as [Symbol, String, nil] How an empty cell is drawn (+:gap+, +:zero+, +:span+).
      # @param show_data_labels_over_max [Boolean, nil] Whether values over the maximum of the axis have data labels.
      # @param from_column [Integer, nil] 0-based index of the first column of the chart.
      # @param from_row [Integer, nil] 0-based index of the first row of the chart.
      # @param to_column [Integer, nil] 0-based index of the last column of the chart, or nil for a chart with a size.
      # @param to_row [Integer, nil] 0-based index of the last row of the chart, or nil for a chart with a size.
      # @param from_column_offset [Numeric, nil] Offset in the first column in points.
      # @param from_row_offset [Numeric, nil] Offset in the first row in points.
      # @param to_column_offset [Numeric, nil] Offset in the last column in points.
      # @param to_row_offset [Numeric, nil] Offset in the last row in points.
      # @param width_emu [Integer, nil] Width in EMUs (English Metric Units) of a chart that has no ending cell.
      # @param height_emu [Integer, nil] Height in EMUs of a chart that has no ending cell.
      # @param edit_as [Symbol, String, nil] What moves and resizes the chart (+:two_cell+, +:one_cell+, +:absolute+).
      # @param frame_title [String, nil] Title of the alternative text.
      # @param frame_macro [String, nil] Macro that a click on the chart runs. An empty text is no macro, as in a file.
      # @param frame_hidden [Boolean, nil] Whether the chart is hidden.
      # @param frame_no_group [Boolean, nil] Whether the chart cannot be grouped.
      # @param published [Boolean, nil] Whether the chart is published with the workbook.
      # @param locks_with_sheet [Boolean, nil] Whether the chart is locked on a protected sheet, or nil for the default, which is locked.
      # @param prints_with_sheet [Boolean, nil] Whether the chart is printed with the sheet, or nil for the default, which is printed.
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      #: (?type: (Symbol | String)?, ?name: String?, ?description: String?, ?title: (Elements::ChartTitle | Hash[Symbol, untyped] | String | Symbol)?, ?auto_title_deleted: bool?, ?series: Array[Elements::ChartSeries | Hash[Symbol, untyped]]?, ?legend: (Elements::ChartLegend | Hash[Symbol, untyped] | false)?, ?data_labels: (Elements::ChartDataLabels | Hash[Symbol, untyped])?, ?category_axis: (Elements::ChartAxis | Hash[Symbol, untyped])?, ?value_axis: (Elements::ChartAxis | Hash[Symbol, untyped])?, ?secondary_value_axis: (Elements::ChartAxis | Hash[Symbol, untyped] | bool)?, ?series_axis: (Elements::ChartAxis | Hash[Symbol, untyped])?, ?plot_area: (Elements::ChartPlotArea | Hash[Symbol, untyped])?, ?chart_space: (Elements::ChartSpace | Hash[Symbol, untyped])?, ?data_table: (Elements::ChartDataTable | Hash[Symbol, untyped] | bool)?, ?floor: (Elements::ChartWall | Hash[Symbol, untyped])?, ?side_wall: (Elements::ChartWall | Hash[Symbol, untyped])?, ?back_wall: (Elements::ChartWall | Hash[Symbol, untyped])?, ?drop_lines: (Elements::ChartLines | Hash[Symbol, untyped] | bool)?, ?high_low_lines: (Elements::ChartLines | Hash[Symbol, untyped] | bool)?, ?series_lines: (Elements::ChartLines | Hash[Symbol, untyped] | bool)?, ?up_down_bars: (Elements::ChartUpDownBars | Hash[Symbol, untyped] | bool)?, ?pivot_formats: Array[Elements::ChartPivotFormat | Hash[Symbol, untyped]]?, ?band_formats: Array[Elements::ChartBandFormat | Hash[Symbol, untyped]]?, ?view_3d: (Elements::ChartView3D | Hash[Symbol, untyped])?, ?protection: (Elements::ChartProtection | Hash[Symbol, untyped])?, ?print_settings: (Elements::ChartPrintSettings | Hash[Symbol, untyped])?, ?grouping: (Symbol | String)?, ?bar_direction: (Symbol | String)?, ?gap_width: Integer?, ?gap_depth: Integer?, ?overlap: Integer?, ?vary_colors: bool?, ?smooth: bool?, ?marker: bool?, ?scatter_style: (Symbol | String)?, ?radar_style: (Symbol | String)?, ?bar_shape: (Symbol | String)?, ?bubble_3d: bool?, ?bubble_scale: Integer?, ?show_negative_bubbles: bool?, ?size_represents: (Symbol | String)?, ?wireframe: bool?, ?first_slice_angle: Integer?, ?hole_size: Integer?, ?of_pie_type: (Symbol | String)?, ?split_type: (Symbol | String)?, ?split_position: Numeric?, ?custom_split: Array[Integer]?, ?second_pie_size: Integer?, ?style: Integer?, ?rounded_corners: bool?, ?plot_visible_only: bool?, ?display_blanks_as: (Symbol | String)?, ?show_data_labels_over_max: bool?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, ?from_column_offset: Numeric?, ?from_row_offset: Numeric?, ?to_column_offset: Numeric?, ?to_row_offset: Numeric?, ?width_emu: Integer?, ?height_emu: Integer?, ?edit_as: (Symbol | String)?, ?frame_title: String?, ?frame_macro: String?, ?frame_hidden: bool?, ?frame_no_group: bool?, ?published: bool?, ?locks_with_sheet: bool?, ?prints_with_sheet: bool?) -> void
      def initialize(type: nil, name: nil, description: nil, title: nil, auto_title_deleted: nil, series: nil, legend: nil, data_labels: nil, category_axis: nil, value_axis: nil, secondary_value_axis: nil, series_axis: nil, plot_area: nil, chart_space: nil, data_table: nil, floor: nil, side_wall: nil, back_wall: nil, drop_lines: nil, high_low_lines: nil, series_lines: nil, up_down_bars: nil, pivot_formats: nil, band_formats: nil, view_3d: nil, protection: nil, print_settings: nil, grouping: nil, bar_direction: nil, gap_width: nil, gap_depth: nil, overlap: nil, vary_colors: nil, smooth: nil, marker: nil, scatter_style: nil, radar_style: nil, bar_shape: nil, bubble_3d: nil, bubble_scale: nil, show_negative_bubbles: nil, size_represents: nil, wireframe: nil, first_slice_angle: nil, hole_size: nil, of_pie_type: nil, split_type: nil, split_position: nil, custom_split: nil, second_pie_size: nil, style: nil, rounded_corners: nil, plot_visible_only: nil, display_blanks_as: nil, show_data_labels_over_max: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, edit_as: nil, frame_title: nil, frame_macro: nil, frame_hidden: nil, frame_no_group: nil, published: nil, locks_with_sheet: nil, prints_with_sheet: nil)
        hold_given(
          type: type, name: name, description: description, title: title, auto_title_deleted: auto_title_deleted,
          series: series, legend: legend.nil? ? DslHelpers::CHART_LEGEND : legend, data_labels: data_labels, category_axis: category_axis,
          value_axis: value_axis, secondary_value_axis: secondary_value_axis, series_axis: series_axis,
          plot_area: plot_area, chart_space: chart_space, data_table: data_table, floor: floor, side_wall: side_wall,
          back_wall: back_wall, drop_lines: drop_lines, high_low_lines: high_low_lines, series_lines: series_lines,
          up_down_bars: up_down_bars, pivot_formats: pivot_formats, band_formats: band_formats, view_3d: view_3d,
          protection: protection, print_settings: print_settings, grouping: grouping, bar_direction: bar_direction,
          gap_width: gap_width, gap_depth: gap_depth, overlap: overlap, vary_colors: vary_colors, smooth: smooth,
          marker: marker, scatter_style: scatter_style, radar_style: radar_style, bar_shape: bar_shape,
          bubble_3d: bubble_3d, bubble_scale: bubble_scale, show_negative_bubbles: show_negative_bubbles,
          size_represents: size_represents, wireframe: wireframe, first_slice_angle: first_slice_angle,
          hole_size: hole_size, of_pie_type: of_pie_type, split_type: split_type, split_position: split_position,
          custom_split: custom_split, second_pie_size: second_pie_size, style: style,
          rounded_corners: rounded_corners, plot_visible_only: plot_visible_only,
          display_blanks_as: display_blanks_as, show_data_labels_over_max: show_data_labels_over_max,
          from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
          from_column_offset: from_column_offset, from_row_offset: from_row_offset,
          to_column_offset: to_column_offset, to_row_offset: to_row_offset, width_emu: width_emu,
          height_emu: height_emu, edit_as: edit_as, frame_title: frame_title, frame_macro: frame_macro,
          frame_hidden: frame_hidden, frame_no_group: frame_no_group, published: published,
          locks_with_sheet: locks_with_sheet, prints_with_sheet: prints_with_sheet
        )
      end

      # Returns a copy with the given attributes replaced. A size takes the place of the end of the
      # chart, bars that a new +grouping:+ stacks get the overlap that puts them on each other, and a
      # +title:+ that is a text keeps the look of the title it replaces.
      #
      # @param discard_unsupported [Boolean] Whether the change may lose what the file has for this chart and the
      #   class does not hold, such as data labels that are taken from cells, which otherwise raises ArgumentError. It discards nothing by
      #   itself: a call that loses nothing returns the same with it.
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Chart]
      # @raise [ArgumentError] If a value is not one the keyword takes in +chart+.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (?discard_unsupported: bool, **untyped changes) -> self
      def with(discard_unsupported: false, **changes)
        changed = super(**DslHelpers.chart_changes(changes, self))
        Ooxml::LostFormats.check!(self, changed, allowed: discard_unsupported) unless Deprecation.called_from_library?
        changed
      end

      # Returns whether a chart without a title has none, where Excel would show the name of the only series.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def auto_title_deleted?
        @auto_title_deleted ? true : false
      end

      # Returns the legend, or nil for a chart without one. A chart that was made without +legend:+ has a
      # legend at the right; {#to_h} has <tt>legend: false</tt> for a chart without a legend.
      #
      # @return [Elements::ChartLegend, nil]
      # @api public
      #: () -> Elements::ChartLegend?
      def legend
        @legend || nil
      end

      # Returns whether the points of the only series have different colors.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def vary_colors?
        @vary_colors ? true : false
      end

      # Returns whether the lines are smooth.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def smooth?
        @smooth ? true : false
      end

      # Returns whether the lines have markers.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def marker?
        @marker ? true : false
      end

      # Returns whether the bubbles are drawn as balls.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bubble_3d?
        @bubble_3d ? true : false
      end

      # Returns whether bubbles of a negative size are shown.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_negative_bubbles?
        @show_negative_bubbles ? true : false
      end

      # Returns whether a surface is drawn as lines without colors.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def wireframe?
        @wireframe ? true : false
      end

      # Returns whether the border of the chart has round corners.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rounded_corners?
        @rounded_corners ? true : false
      end

      # Returns whether the values of hidden rows and columns are left out.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def plot_visible_only?
        @plot_visible_only ? true : false
      end

      # Returns whether values over the maximum of the axis have data labels.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def show_data_labels_over_max?
        @show_data_labels_over_max ? true : false
      end

      # Returns whether the chart is hidden.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def frame_hidden?
        @frame_hidden ? true : false
      end

      # Returns whether the chart cannot be grouped.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def frame_no_group?
        @frame_no_group ? true : false
      end

      # Returns whether the chart is published with the workbook.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def published?
        @published ? true : false
      end

      # Returns whether the chart is locked on a protected sheet, which it is unless it says that it is not.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_with_sheet?
        @locks_with_sheet != false
      end

      # Returns whether the chart is printed with the sheet, which it is unless it says that it is not.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def prints_with_sheet?
        @prints_with_sheet != false
      end

      private

      #: (Hash[Symbol, untyped] given) -> Hash[Symbol, untyped]
      def given_members(given)
        members = super
        # A new type is one for the series that the chart has.
        series = members.fetch(:series) { @series if given.key?(:type) }
        DslHelpers.check_chart_markers(series, given.fetch(:type) { @type })
        members
      end
    end
  end
end
