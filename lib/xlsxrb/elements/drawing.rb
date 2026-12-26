# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Conversion between the units a caller gives the numbers of a drawing or a chart in
    # (points, percent, degrees) and the units DrawingML stores them in (EMU, thousandths
    # of a percent, 60,000ths of a degree).
    #
    # @api private
    module DrawingUnits
      # How many DrawingML units make one point, one percent, and one degree.
      PER_UNIT = { points: 12_700, percent: 1_000, degrees: 60_000 }.freeze

      # Returns a number of points, percent, or degrees as the Integer DrawingML stores.
      #
      # @param value [Integer, Float] The number in +unit+.
      # @param unit [Symbol] +:points+, +:percent+, or +:degrees+.
      # @param turn [Integer, nil] For an angle that is stored from 0 up to a full turn, the
      #   size of a turn in the stored unit: -90 degrees is then stored as 270 degrees.
      # @return [Integer]
      #: (Integer | Float value, Symbol unit, ?Integer? turn) -> Integer
      def self.to_ooxml(value, unit, turn = nil)
        number = (value * PER_UNIT.fetch(unit)).round
        turn ? number % turn : number
      end

      # Returns a number DrawingML stores as a Float of points, percent, or degrees, and a
      # value that is not a number as it is.
      #
      # @param value [Object] The stored number, or what a file held in its place.
      # @param unit [Symbol] +:points+, +:percent+, or +:degrees+.
      # @return [Object]
      #: (untyped value, Symbol unit) -> untyped
      def self.from_ooxml(value, unit)
        value.is_a?(Numeric) ? value.fdiv(PER_UNIT.fetch(unit)) : value
      end
    end

    # The parts of a drawing value object that are a Hash of named keys, such as a gradient
    # stop and the end of a line.
    #
    # @api private
    module DrawingParts
      # Returns a part given as a Hash as a frozen Hash: each value as the block returns it for
      # its key, and without the keys whose value is nil.
      #
      # @param name [Symbol] The attribute that holds the part, for the error message.
      # @param value [Hash] The part.
      # @param keys [Array<Symbol>] The keys the part has.
      # @return [Hash{Symbol => Object}]
      # @raise [ArgumentError] If +value+ is not a Hash, or has a key that is not in +keys+.
      #: (Symbol name, untyped value, Array[Symbol] keys) { (Symbol, untyped) -> untyped } -> Hash[Symbol, untyped]
      def self.record(name, value, keys)
        valid = value.is_a?(Hash) && (value.keys - keys).empty?
        raise ArgumentError, "#{name} must be a Hash of #{keys.map { |key| "#{key}:" }.join(", ")} (got #{value.inspect})" unless valid

        value.to_h { |key, item| [key, yield(key, item)] }.compact.freeze
      end

      # Returns parts given as an Array of Hashes as a frozen Array of the Hashes {record} returns.
      #
      # @param name [Symbol] The attribute that holds the parts, for the error message.
      # @param values [Array<Hash>] The parts.
      # @param keys [Array<Symbol>] The keys each part has.
      # @return [Array<Hash{Symbol => Object}>]
      # @raise [ArgumentError] If +values+ is not an Array, or {record} raises for a part.
      #: (Symbol name, untyped values, Array[Symbol] keys) { (Symbol, untyped) -> untyped } -> Array[Hash[Symbol, untyped]]
      def self.records(name, values, keys, &)
        raise ArgumentError, "#{name} must be an Array (got #{values.inspect})" unless values.is_a?(Array)

        values.map { |value| record(name, value, keys, &) }.freeze
      end
    end

    # A DrawingML color: the color of a line, of a fill, of a gradient stop, or of a pattern.
    #
    # The color is an RGB value or a color of the theme, with an optional transparency and
    # optional transforms. The numbers are in percent, and in degrees for a hue.
    #
    # @example
    #   color = Elements::DrawingColor.new(scheme: :accent1, alpha: 50, transforms: [{ type: :luminance_modulation, value: 75 }])
    #   color.scheme     #=> :accent1
    #   color.alpha      #=> 50.0
    #   color.transforms #=> [{ type: :luminance_modulation, value: 75.0 }]
    #
    # @api public
    class DrawingColor
      include MetadataRecord

      value_attributes :rgb, :scheme, :alpha, :transforms

      TRANSFORM_KEYS = %i[type value].freeze
      DEGREE_TRANSFORMS = %i[hue hue_offset].freeze
      private_constant :TRANSFORM_KEYS, :DEGREE_TRANSFORMS

      # RGB value as 6 hex digits, or nil for a color of the theme.
      attr_reader :rgb #: String?
      # Color of the theme, such as +:accent1+, or nil for an RGB value. A name that is not in
      # the schema is kept as the String a file gave.
      attr_reader :scheme #: (Symbol | String)?
      # Opacity in percent: 100.0 is opaque and 0.0 is transparent. nil when the color has none.
      attr_reader :alpha #: Float?
      # Transforms in the order they apply, each <tt>{ type:, value: }</tt>: the type a Symbol such
      # as +:luminance_modulation+, the value in percent, or in degrees for +:hue+ and
      # +:hue_offset+. A transform that takes no value, such as +:gray+, has no +value:+. Empty
      # without transforms.
      attr_reader :transforms #: Array[Hash[Symbol, untyped]]

      # @param rgb [String, nil] RGB value as 6 hex digits.
      # @param scheme [Symbol, String, nil] Color of the theme; an OOXML name such as "bg1" becomes its Symbol.
      # @param alpha [Numeric, nil] Opacity in percent; kept as a Float.
      # @param transforms [Array<Hash>, nil] Transforms, each <tt>{ type:, value: }</tt>; an OOXML name
      #   such as "lumMod" becomes its Symbol, and a value is kept as a Float.
      # @raise [ArgumentError] If +transforms+ is not an Array of such Hashes.
      #: (?rgb: String?, ?scheme: (Symbol | String)?, ?alpha: Numeric?, ?transforms: Array[Hash[Symbol, untyped]]?) -> void
      def initialize(rgb: nil, scheme: nil, alpha: nil, transforms: nil)
        @rgb = rgb
        @scheme = Enums.from_xml(:scheme_color, scheme)
        @alpha = MetadataRecord.float(alpha)
        @transforms = DrawingParts.records(:transforms, transforms || EMPTY_ARRAY, TRANSFORM_KEYS) do |key, item|
          key.equal?(:type) ? Enums.from_xml(:color_transform, item) : MetadataRecord.float(item)
        end
        freeze
      end

      # Returns +value+ as a color: nil and a color as they are, a String as an RGB value, and a
      # Hash of the keywords of the constructor as a new color.
      #
      # @api private
      # @param value [Elements::DrawingColor, Hash, String, nil]
      # @return [Elements::DrawingColor, nil]
      # @raise [ArgumentError] If +value+ is none of these.
      #: (untyped value) -> Elements::DrawingColor?
      def self.normalize(value)
        case value
        when nil, DrawingColor then value
        when String then new(rgb: value)
        when Hash then new(**value)
        else raise ArgumentError, "invalid drawing color: #{value.inspect}"
        end
      end

      # Returns the color a part of a drawing or a chart holds in the units of DrawingML.
      #
      # @api private
      # @param color [String, Hash, nil] The color as the writer takes it: 6 hex digits, or
      #   <tt>{ scheme: }</tt> with an optional +transforms:+.
      # @param alpha [Integer, nil] The opacity the part holds beside the color, in thousandths of a percent.
      # @param transforms [Array<Hash>, nil] The transforms the part holds beside the color, each
      #   <tt>{ type:, val: }</tt>; the transforms inside +color+ take their place, as in the writer.
      # @return [Elements::DrawingColor, nil] nil without a color. Without +alpha+, a first
      #   transform that is an alpha is the opacity of the color.
      #: (untyped color, ?alpha: untyped, ?transforms: untyped) -> Elements::DrawingColor?
      def self.from_ooxml(color, alpha: nil, transforms: nil)
        return nil if color.nil?

        held = color.is_a?(Hash) ? color : { rgb: color }
        list = held[:transforms] || transforms || EMPTY_ARRAY
        first = list.first
        if alpha.nil? && first && Enums.from_xml(:color_transform, first[:type]).equal?(:alpha)
          alpha = first[:val]
          list = list.drop(1)
        end
        new(rgb: held[:rgb], scheme: held[:scheme], alpha: DrawingUnits.from_ooxml(alpha, :percent), transforms: list.map { |transform| transform_from_ooxml(transform) })
      end

      # @api private
      #: (Hash[Symbol, untyped] transform) -> Hash[Symbol, untyped]
      def self.transform_from_ooxml(transform)
        type = Enums.from_xml(:color_transform, transform[:type])
        { type: type, value: DrawingUnits.from_ooxml(transform[:val], DEGREE_TRANSFORMS.include?(type) ? :degrees : :percent) }
      end
    end

    # A DrawingML pattern fill: a preset pattern and its two colors.
    #
    # @example
    #   pattern = Elements::DrawingPattern.new(preset: :light_horizontal, foreground_color: "FF0000")
    #   pattern.preset               #=> :light_horizontal
    #   pattern.foreground_color.rgb #=> "FF0000"
    #
    # @api public
    class DrawingPattern
      include MetadataRecord

      value_attributes :preset, :foreground_color, :background_color

      # Preset pattern, such as +:percent50+ or +:light_horizontal+. A name that is not in the
      # schema is kept as the String a file gave.
      attr_reader :preset #: (Symbol | String)?
      # Color of the pattern, or nil.
      attr_reader :foreground_color #: Elements::DrawingColor?
      # Color behind the pattern, or nil.
      attr_reader :background_color #: Elements::DrawingColor?

      # @param preset [Symbol, String, nil] Preset pattern; an OOXML name such as "ltHorz" becomes its Symbol.
      # @param foreground_color [Elements::DrawingColor, Hash, String, nil] Color of the pattern.
      # @param background_color [Elements::DrawingColor, Hash, String, nil] Color behind the pattern.
      # @raise [ArgumentError] If a color is not a color.
      #: (?preset: (Symbol | String)?, ?foreground_color: untyped, ?background_color: untyped) -> void
      def initialize(preset: nil, foreground_color: nil, background_color: nil)
        @preset = Enums.from_xml(:pattern_preset, preset)
        @foreground_color = DrawingColor.normalize(foreground_color)
        @background_color = DrawingColor.normalize(background_color)
        freeze
      end

      # Returns the pattern a part holds in the tokens of DrawingML.
      #
      # @api private
      # @param pattern [Hash] The pattern as the writer takes it: <tt>{ preset:, fg_color:, bg_color: }</tt>.
      # @return [Elements::DrawingPattern]
      #: (Hash[Symbol, untyped] pattern) -> Elements::DrawingPattern
      def self.from_ooxml(pattern)
        new(preset: pattern[:preset], foreground_color: DrawingColor.from_ooxml(pattern[:fg_color]), background_color: DrawingColor.from_ooxml(pattern[:bg_color]))
      end
    end

    # A DrawingML gradient fill: its stops, and its direction or its path.
    #
    # @example
    #   gradient = Elements::DrawingGradient.new(stops: [{ position: 0, color: "FFFFFF" }, { position: 100, color: "4F81BD" }], angle: 90)
    #   gradient.angle                  #=> 90.0
    #   gradient.stops.last[:position]  #=> 100.0
    #   gradient.stops.last[:color].rgb #=> "4F81BD"
    #
    # @api public
    class DrawingGradient
      include MetadataRecord

      value_attributes :stops, :angle, :scaled, :path, :flip, :rotate_with_shape, :tile_rect

      STOP_KEYS = %i[position color].freeze
      RECT_NAMES = { l: :left, t: :top, r: :right, b: :bottom }.freeze
      private_constant :STOP_KEYS, :RECT_NAMES

      # Stops in the order the file has them, each <tt>{ position:, color: }</tt>: the position
      # in percent along the gradient, and the color as an {Elements::DrawingColor}. Empty
      # without stops.
      attr_reader :stops #: Array[Hash[Symbol, untyped]]
      # Direction of a linear gradient in degrees, or nil.
      attr_reader :angle #: Float?
      # Whether the direction of a linear gradient follows the proportions of the shape, or nil.
      attr_reader :scaled #: bool?
      # Path of a gradient that is not linear (+:shape+, +:circle+, +:rectangle+), or nil.
      attr_reader :path #: (Symbol | String)?
      # Direction in which the gradient is mirrored when it repeats (+:none+, +:x+, +:y+, +:xy+), or nil.
      attr_reader :flip #: (Symbol | String)?
      # Whether the gradient turns with the shape, or nil.
      attr_reader :rotate_with_shape #: bool?
      # Rectangle the gradient repeats in, <tt>{ left:, top:, right:, bottom: }</tt> in percent, or nil.
      attr_reader :tile_rect #: Hash[Symbol, untyped]?

      # @param stops [Array<Hash>, nil] Stops, each <tt>{ position:, color: }</tt>; a position is kept as
      #   a Float, and a color is an {Elements::DrawingColor}, a Hash of its keywords, or 6 hex digits.
      # @param angle [Numeric, nil] Direction of a linear gradient in degrees; kept as a Float.
      # @param scaled [Boolean, nil] Whether the direction follows the proportions of the shape.
      # @param path [Symbol, String, nil] Path of a gradient that is not linear; an OOXML name such as "rect" becomes its Symbol.
      # @param flip [Symbol, String, nil] Direction in which the gradient is mirrored when it repeats.
      # @param rotate_with_shape [Boolean, nil] Whether the gradient turns with the shape.
      # @param tile_rect [Hash, nil] Rectangle the gradient repeats in, <tt>{ left:, top:, right:, bottom: }</tt>
      #   in percent; a side is kept as a Float.
      # @raise [ArgumentError] If +stops+ is not an Array of such Hashes, a color is not a color, or
      #   +tile_rect+ is not such a Hash.
      #: (?stops: Array[Hash[Symbol, untyped]]?, ?angle: Numeric?, ?scaled: bool?, ?path: (Symbol | String)?, ?flip: (Symbol | String)?, ?rotate_with_shape: bool?, ?tile_rect: Hash[Symbol, untyped]?) -> void
      def initialize(stops: nil, angle: nil, scaled: nil, path: nil, flip: nil, rotate_with_shape: nil, tile_rect: nil)
        @stops = DrawingParts.records(:stops, stops || EMPTY_ARRAY, STOP_KEYS) do |key, item|
          key.equal?(:color) ? DrawingColor.normalize(item) : MetadataRecord.float(item)
        end
        @angle = MetadataRecord.float(angle)
        @scaled = scaled
        @path = Enums.from_xml(:gradient_path, path)
        @flip = Enums.from_xml(:tile_flip, flip)
        @rotate_with_shape = rotate_with_shape
        @tile_rect = tile_rect && DrawingParts.record(:tile_rect, tile_rect, RECT_NAMES.values) { |_side, item| MetadataRecord.float(item) }
        freeze
      end

      # Returns whether the direction of a linear gradient follows the proportions of the shape.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def scaled?
        @scaled ? true : false
      end

      # Returns whether the gradient turns with the shape.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rotate_with_shape?
        @rotate_with_shape ? true : false
      end

      # Converts the gradient to a Hash of non-nil attributes, with the color of each stop as a Hash.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        super.merge(stops: @stops.map { |stop| stop.transform_values { |item| item.instance_of?(DrawingColor) ? item.to_hash : item }.freeze }.freeze).freeze
      end

      alias to_hash to_h

      # Returns the gradient a part holds in the units and tokens of DrawingML.
      #
      # @api private
      # @param gradient [Hash] The gradient as the writer takes it: <tt>{ stops: [{ pos:, color: }],
      #   angle:, scaled:, path:, flip:, rot_with_shape:, tile_rect: { l:, t:, r:, b: } }</tt>.
      # @return [Elements::DrawingGradient] A gradient with a path has no angle, as the writer
      #   writes the path alone.
      #: (Hash[Symbol, untyped] gradient) -> Elements::DrawingGradient
      def self.from_ooxml(gradient)
        linear = gradient[:angle] && !gradient[:path]
        scaled = gradient[:scaled] ? true : false
        new(
          stops: (gradient[:stops] || EMPTY_ARRAY).map { |stop| { position: DrawingUnits.from_ooxml(stop[:pos], :percent), color: DrawingColor.from_ooxml(stop[:color]) } },
          angle: (DrawingUnits.from_ooxml(gradient.fetch(:angle), :degrees) if linear),
          scaled: (scaled if linear),
          path: gradient[:path],
          flip: gradient[:flip],
          rotate_with_shape: gradient[:rot_with_shape],
          tile_rect: gradient[:tile_rect]&.to_h { |side, item| [RECT_NAMES.fetch(side, side), DrawingUnits.from_ooxml(item, :percent)] }
        )
      end
    end

    # The fill of a part of a drawing or a chart: one color, no fill, a gradient, or a pattern.
    #
    # @example
    #   fill = Elements::DrawingFill.new(color: { scheme: :accent1, alpha: 50 })
    #   fill.color.scheme #=> :accent1
    #   fill.none?        #=> false
    #
    # @api public
    class DrawingFill
      include MetadataRecord

      value_attributes :color, :none, :gradient, :pattern

      # Color of a solid fill, or nil.
      attr_reader :color #: Elements::DrawingColor?
      # true for a part that is not filled, or nil.
      attr_reader :none #: bool?
      # Gradient of a gradient fill, or nil.
      attr_reader :gradient #: Elements::DrawingGradient?
      # Pattern of a pattern fill, or nil.
      attr_reader :pattern #: Elements::DrawingPattern?

      # @param color [Elements::DrawingColor, Hash, String, nil] Color of a solid fill.
      # @param none [Boolean, nil] true for a part that is not filled.
      # @param gradient [Elements::DrawingGradient, Hash, nil] Gradient of a gradient fill.
      # @param pattern [Elements::DrawingPattern, Hash, nil] Pattern of a pattern fill.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?color: untyped, ?none: bool?, ?gradient: untyped, ?pattern: untyped) -> void
      def initialize(color: nil, none: nil, gradient: nil, pattern: nil)
        @color = DrawingColor.normalize(color)
        @none = none
        @gradient = MetadataRecord.part(DrawingGradient, :gradient, gradient)
        @pattern = MetadataRecord.part(DrawingPattern, :pattern, pattern)
        freeze
      end

      # Returns whether the part is not filled.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def none?
        @none ? true : false
      end

      # Returns the fill a part holds in the units and tokens of DrawingML, or nil for a part
      # that holds none. Of several kinds of fill, the one the writer writes is returned: no
      # fill before a color, a color before a gradient, and a gradient before a pattern.
      #
      # @api private
      # @param none [Boolean, nil] Whether the part is not filled.
      # @param color [String, Hash, nil] The color, as {Elements::DrawingColor.from_ooxml} takes it.
      # @param alpha [Integer, nil] The opacity the part holds beside the color.
      # @param transforms [Array<Hash>, nil] The transforms the part holds beside the color.
      # @param gradient [Hash, nil] The gradient, as {Elements::DrawingGradient.from_ooxml} takes it.
      # @param pattern [Hash, nil] The pattern, as {Elements::DrawingPattern.from_ooxml} takes it.
      # @return [Elements::DrawingFill, nil]
      #: (?none: untyped, ?color: untyped, ?alpha: untyped, ?transforms: untyped, ?gradient: untyped, ?pattern: untyped) -> Elements::DrawingFill?
      def self.from_ooxml(none: nil, color: nil, alpha: nil, transforms: nil, gradient: nil, pattern: nil)
        if none then new(none: true)
        elsif color then new(color: DrawingColor.from_ooxml(color, alpha: alpha, transforms: transforms))
        elsif gradient then new(gradient: DrawingGradient.from_ooxml(gradient))
        elsif pattern then new(pattern: DrawingPattern.from_ooxml(pattern))
        end
      end
    end

    # The line of a part of a drawing or a chart: the outline of an image or a shape, the line of
    # a series, the border of a legend.
    #
    # A width is in points, and the limit of a miter join and the lengths of a custom dash are
    # in percent.
    #
    # @example
    #   line = Elements::DrawingLine.new(color: "FF0000", width: 1.5, dash: :system_dash)
    #   line.color.rgb #=> "FF0000"
    #   line.width     #=> 1.5
    #   line.dash      #=> :system_dash
    #
    # @api public
    class DrawingLine
      include MetadataRecord

      value_attributes :color, :none, :width, :dash, :custom_dash, :cap, :compound, :alignment, :join, :miter_limit, :head_end, :tail_end

      END_CATEGORIES = { type: :line_end_type, width: :line_end_size, length: :line_end_size }.freeze
      END_NAMES = { type: :type, w: :width, len: :length }.freeze
      DASH_STOP_NAMES = { d: :dash, sp: :space }.freeze
      private_constant :END_CATEGORIES, :END_NAMES, :DASH_STOP_NAMES

      # Color of the line, or nil.
      attr_reader :color #: Elements::DrawingColor?
      # true for a part that has no line, or nil.
      attr_reader :none #: bool?
      # Width in points, or nil.
      attr_reader :width #: Float?
      # Preset dash, such as +:dash+ or +:system_dot+, or nil.
      attr_reader :dash #: (Symbol | String)?
      # Custom dash, each stop <tt>{ dash:, space: }</tt> in percent of the width of the line, or
      # nil for a line that has none.
      attr_reader :custom_dash #: Array[Hash[Symbol, untyped]]?
      # Cap of the ends of the line (+:round+, +:square+, +:flat+), or nil.
      attr_reader :cap #: (Symbol | String)?
      # Compound type (+:single+, +:double+, +:thick_thin+, +:thin_thick+, +:triple+), or nil.
      attr_reader :compound #: (Symbol | String)?
      # Alignment of the line on the edge of the part (+:center+, +:inset+), or nil.
      attr_reader :alignment #: (Symbol | String)?
      # Join of two segments (+:round+, +:bevel+, +:miter+), or nil.
      attr_reader :join #: (Symbol | String)?
      # Limit of a miter join in percent, or nil.
      attr_reader :miter_limit #: Float?
      # Decoration at the start of the line, <tt>{ type:, width:, length: }</tt>, or nil.
      attr_reader :head_end #: Hash[Symbol, untyped]?
      # Decoration at the end of the line, <tt>{ type:, width:, length: }</tt>, or nil.
      attr_reader :tail_end #: Hash[Symbol, untyped]?

      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the line.
      # @param none [Boolean, nil] true for a part that has no line.
      # @param width [Numeric, nil] Width in points; kept as a Float.
      # @param dash [Symbol, String, nil] Preset dash; an OOXML name such as "sysDash" becomes its Symbol.
      # @param custom_dash [Array<Hash>, nil] Custom dash, each stop <tt>{ dash:, space: }</tt> in percent;
      #   a length is kept as a Float.
      # @param cap [Symbol, String, nil] Cap of the ends of the line.
      # @param compound [Symbol, String, nil] Compound type.
      # @param alignment [Symbol, String, nil] Alignment of the line on the edge of the part.
      # @param join [Symbol, String, nil] Join of two segments.
      # @param miter_limit [Numeric, nil] Limit of a miter join in percent; kept as a Float.
      # @param head_end [Hash, nil] Decoration at the start of the line, <tt>{ type:, width:, length: }</tt>.
      # @param tail_end [Hash, nil] Decoration at the end of the line, in the same form.
      # @raise [ArgumentError] If +color+ is not a color, +custom_dash+ is not an Array of such
      #   Hashes, or an end is not such a Hash.
      #: (?color: untyped, ?none: bool?, ?width: Numeric?, ?dash: (Symbol | String)?, ?custom_dash: Array[Hash[Symbol, untyped]]?, ?cap: (Symbol | String)?, ?compound: (Symbol | String)?, ?alignment: (Symbol | String)?, ?join: (Symbol | String)?, ?miter_limit: Numeric?, ?head_end: Hash[Symbol, untyped]?, ?tail_end: Hash[Symbol, untyped]?) -> void
      def initialize(color: nil, none: nil, width: nil, dash: nil, custom_dash: nil, cap: nil, compound: nil, alignment: nil, join: nil, miter_limit: nil, head_end: nil, tail_end: nil)
        @color = DrawingColor.normalize(color)
        @none = none
        @width = MetadataRecord.float(width)
        @dash = Enums.from_xml(:line_dash, dash)
        @custom_dash = custom_dash && DrawingParts.records(:custom_dash, custom_dash, DASH_STOP_NAMES.values) { |_key, item| MetadataRecord.float(item) }
        @cap = Enums.from_xml(:line_cap, cap)
        @compound = Enums.from_xml(:line_compound, compound)
        @alignment = Enums.from_xml(:line_alignment, alignment)
        @join = Enums.from_xml(:line_join, join)
        @miter_limit = MetadataRecord.float(miter_limit)
        @head_end = DrawingLine.line_end(:head_end, head_end)
        @tail_end = DrawingLine.line_end(:tail_end, tail_end)
        freeze
      end

      # Returns whether the part has no line.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def none?
        @none ? true : false
      end

      # @api private
      #: (Symbol name, untyped value) -> Hash[Symbol, untyped]?
      def self.line_end(name, value)
        value && DrawingParts.record(name, value, END_CATEGORIES.keys) { |key, item| Enums.from_xml(END_CATEGORIES.fetch(key), item) }
      end

      # Returns the line a part holds in the units and tokens of DrawingML, or nil for a part
      # that holds none. The line is the one the writer writes: a part that has no line gives a
      # line with +none+ alone, a custom dash takes the place of a preset dash, and a limit is
      # kept with a miter join only.
      #
      # @api private
      # @param none [Boolean, nil] Whether the part has no line.
      # @param color [String, Hash, nil] The color, as {Elements::DrawingColor.from_ooxml} takes it.
      # @param alpha [Integer, nil] The opacity the part holds beside the color.
      # @param transforms [Array<Hash>, nil] The transforms the part holds beside the color.
      # @param width [Integer, nil] The width in EMU.
      # @param width_points [Numeric, nil] The width in points, for a part that holds points.
      # @param dash [Symbol, String, nil] The preset dash, as a canonical Symbol or an OOXML token; the
      #   same holds for +cap+, +compound+, +alignment+, and +join+.
      # @param custom_dash [Array<Hash>, nil] The custom dash, each stop <tt>{ d:, sp: }</tt> in
      #   thousandths of a percent.
      # @param miter_limit [Integer, nil] The limit of a miter join in thousandths of a percent.
      # @param head_end [Hash, nil] The start of the line, <tt>{ type:, w:, len: }</tt>; the same holds for +tail_end+.
      # @return [Elements::DrawingLine, nil]
      #: (?none: untyped, ?color: untyped, ?alpha: untyped, ?transforms: untyped, ?width: untyped, ?width_points: untyped, ?dash: untyped, ?custom_dash: untyped, ?cap: untyped, ?compound: untyped, ?alignment: untyped, ?join: untyped, ?miter_limit: untyped, ?head_end: untyped, ?tail_end: untyped) -> Elements::DrawingLine?
      def self.from_ooxml(none: nil, color: nil, alpha: nil, transforms: nil, width: nil, width_points: nil, dash: nil, custom_dash: nil, cap: nil, compound: nil, alignment: nil, join: nil, miter_limit: nil, head_end: nil, tail_end: nil)
        return new(none: true) if none

        parts = {
          color: DrawingColor.from_ooxml(color, alpha: alpha, transforms: transforms),
          width: width_points || DrawingUnits.from_ooxml(width, :points),
          dash: (dash unless custom_dash),
          custom_dash: custom_dash&.map { |stop| stop.transform_keys(DASH_STOP_NAMES).transform_values { |item| DrawingUnits.from_ooxml(item, :percent) } },
          cap: cap,
          compound: compound,
          alignment: alignment,
          join: join,
          miter_limit: (DrawingUnits.from_ooxml(miter_limit, :percent) if Enums.from_xml(:line_join, join).equal?(:miter)),
          head_end: head_end&.transform_keys(END_NAMES),
          tail_end: tail_end&.transform_keys(END_NAMES)
        }.compact
        new(**parts) unless parts.empty?
      end
    end
  end
end
