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

    # The parts of a drawing value object that are a Hash of named keys: the transforms of a color.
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

      # Returns the color as the writer takes it: 6 hex digits, or a Hash of +scheme:+ or +rgb:+ and
      # +transforms:+, the opacity as the first of them. It is what {.from_ooxml} takes.
      #
      # @api private
      # @return [String, Hash{Symbol => Object}]
      #: () -> (String | Hash[Symbol, untyped])
      def to_ooxml
        list = transforms.map do |transform|
          type = transform[:type]
          value = transform[:value]
          held = { type: Enums.to_xml(:color_transform, type) } #: Hash[Symbol, untyped]
          held[:val] = DrawingUnits.to_ooxml(value, DEGREE_TRANSFORMS.include?(type) ? :degrees : :percent) if value
          held
        end
        list = [{ type: "alpha", val: DrawingUnits.to_ooxml(alpha, :percent) }, *list] if alpha
        color = scheme ? { scheme: Enums.to_xml(:scheme_color, scheme) } : rgb
        return color || "" if list.empty?

        { **(color.is_a?(Hash) ? color : { rgb: color }), transforms: list }
      end

      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Hash[Symbol, untyped] transform) -> Hash[Symbol, untyped]
      def self.transform_from_ooxml(transform)
        Deprecation.warn_internal("Elements::DrawingColor.transform_from_ooxml")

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
      # @param pattern [Hash] The pattern as the writer takes it: <tt>{ preset:, foreground_color:, background_color: }</tt>.
      # @return [Elements::DrawingPattern]
      #: (Hash[Symbol, untyped] pattern) -> Elements::DrawingPattern
      def self.from_ooxml(pattern)
        new(preset: pattern[:preset], foreground_color: DrawingColor.from_ooxml(pattern[:foreground_color]), background_color: DrawingColor.from_ooxml(pattern[:background_color]))
      end
    end

    # A stop of the gradient of a drawing: a color, and where on the way of the gradient it is.
    #
    # @example
    #   stop = Elements::DrawingGradientStop.new(position: 50, color: "4F81BD")
    #   stop.position  #=> 50.0
    #   stop.color.rgb #=> "4F81BD"
    #
    # @api public
    class DrawingGradientStop
      include MetadataRecord

      value_attributes :position, :color

      # Position in percent along the gradient, or nil.
      attr_reader :position #: Float?
      # Color, or nil.
      attr_reader :color #: Elements::DrawingColor?

      # @param position [Numeric, nil] Position in percent along the gradient; kept as a Float.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color.
      # @raise [ArgumentError] If +color+ is not a color.
      #: (?position: Numeric?, ?color: untyped) -> void
      def initialize(position: nil, color: nil)
        @position = MetadataRecord.float(position)
        @color = DrawingColor.normalize(color)
        freeze
      end
    end

    # The rectangle that the gradient of a drawing repeats in. Each side is the distance from that of
    # the part, in percent of its size.
    #
    # @example
    #   rectangle = Elements::DrawingTileRect.new(left: 10, bottom: -5)
    #   rectangle.left #=> 10.0
    #   rectangle.top  #=> nil
    #
    # @api public
    class DrawingTileRect
      include MetadataRecord

      value_attributes :left, :top, :right, :bottom

      # Left side in percent, or nil.
      attr_reader :left #: (Float | String)?
      # Top side in percent, or nil.
      attr_reader :top #: (Float | String)?
      # Right side in percent, or nil.
      attr_reader :right #: (Float | String)?
      # Bottom side in percent, or nil.
      attr_reader :bottom #: (Float | String)?

      # @param left [Numeric, String, nil] Left side in percent; kept as a Float, as the other sides are. A file can hold a text such as "50%", which stays one.
      # @param top [Numeric, String, nil] Top side in percent.
      # @param right [Numeric, String, nil] Right side in percent.
      # @param bottom [Numeric, String, nil] Bottom side in percent.
      #: (?left: (Numeric | String)?, ?top: (Numeric | String)?, ?right: (Numeric | String)?, ?bottom: (Numeric | String)?) -> void
      def initialize(left: nil, top: nil, right: nil, bottom: nil)
        @left = MetadataRecord.float(left)
        @top = MetadataRecord.float(top)
        @right = MetadataRecord.float(right)
        @bottom = MetadataRecord.float(bottom)
        freeze
      end
    end

    # A DrawingML gradient fill: its stops, and its direction or its path.
    #
    # The gradient of the fill of a cell ({GradientFill}) has other names and units, those of its own element: its
    # direction is +degree+, and the positions of its stops are from 0 to 1. Here they are +angle+ and positions
    # from 0 to 100, in percent. The Hash of one does not make the other.
    #
    # @example
    #   gradient = Elements::DrawingGradient.new(stops: [{ position: 0, color: "FFFFFF" }, { position: 100, color: "4F81BD" }], angle: 90)
    #   gradient.angle                #=> 90.0
    #   gradient.stops.last.position  #=> 100.0
    #   gradient.stops.last.color.rgb #=> "4F81BD"
    #
    # @api public
    class DrawingGradient
      include MetadataRecord

      value_attributes :stops, :angle, :scaled, :path, :flip, :rotate_with_shape, :tile_rect

      RECT_NAMES = { l: :left, t: :top, r: :right, b: :bottom }.freeze
      private_constant :RECT_NAMES

      # Stops in the order the file has them. Empty without stops.
      attr_reader :stops #: Array[Elements::DrawingGradientStop]
      # Direction of a linear gradient in degrees, or nil.
      attr_reader :angle #: Float?
      # Path of a gradient that is not linear (+:shape+, +:circle+, +:rectangle+), or nil.
      attr_reader :path #: (Symbol | String)?
      # Direction in which the gradient is mirrored when it repeats (+:none+, +:x+, +:y+, +:xy+), or nil.
      attr_reader :flip #: (Symbol | String)?
      # Rectangle the gradient repeats in, or nil.
      attr_reader :tile_rect #: Elements::DrawingTileRect?

      # @param stops [Array<Elements::DrawingGradientStop, Hash>, nil] Stops, each an object or
      #   <tt>{ position:, color: }</tt>.
      # @param angle [Numeric, nil] Direction of a linear gradient in degrees; kept as a Float.
      # @param scaled [Boolean, nil] Whether the direction follows the proportions of the shape.
      # @param path [Symbol, String, nil] Path of a gradient that is not linear; an OOXML name such as "rect" becomes its Symbol.
      # @param flip [Symbol, String, nil] Direction in which the gradient is mirrored when it repeats.
      # @param rotate_with_shape [Boolean, nil] Whether the gradient turns with the shape.
      # @param tile_rect [Elements::DrawingTileRect, Hash, nil] Rectangle the gradient repeats in, an object or
      #   <tt>{ left:, top:, right:, bottom: }</tt> in percent.
      # @raise [ArgumentError] If +stops+ is not an Array of such parts, a color is not a color, or
      #   +tile_rect+ is not such a part.
      #: (?stops: Array[Elements::DrawingGradientStop | Hash[Symbol, untyped]]?, ?angle: Numeric?, ?scaled: bool?, ?path: (Symbol | String)?, ?flip: (Symbol | String)?, ?rotate_with_shape: bool?, ?tile_rect: (Elements::DrawingTileRect | Hash[Symbol, untyped])?) -> void
      def initialize(stops: nil, angle: nil, scaled: nil, path: nil, flip: nil, rotate_with_shape: nil, tile_rect: nil)
        @stops = MetadataRecord.parts(DrawingGradientStop, :stops, stops) || EMPTY_ARRAY
        @angle = MetadataRecord.float(angle)
        @scaled = scaled
        @path = Enums.from_xml(:gradient_path, path)
        @flip = Enums.from_xml(:tile_flip, flip)
        @rotate_with_shape = rotate_with_shape
        @tile_rect = MetadataRecord.part(DrawingTileRect, :tile_rect, tile_rect)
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

    # A dash of the custom dash of a line, and the space after it, in percent of the width of the line.
    #
    # @example
    #   stop = Elements::DrawingDashStop.new(dash: 300, space: 100)
    #   stop.dash  #=> 300.0
    #   stop.space #=> 100.0
    #
    # @api public
    class DrawingDashStop
      include MetadataRecord

      value_attributes :dash, :space

      # Length of the dash in percent, or nil.
      attr_reader :dash #: Float?
      # Length of the space in percent, or nil.
      attr_reader :space #: Float?

      # @param dash [Numeric, nil] Length of the dash in percent; kept as a Float.
      # @param space [Numeric, nil] Length of the space in percent; kept as a Float.
      #: (?dash: Numeric?, ?space: Numeric?) -> void
      def initialize(dash: nil, space: nil)
        @dash = MetadataRecord.float(dash)
        @space = MetadataRecord.float(space)
        freeze
      end
    end

    # The decoration at an end of a line, such as an arrow.
    #
    # @example
    #   line_end = Elements::DrawingLineEnd.new(type: :triangle, width: :large)
    #   line_end.type  #=> :triangle
    #   line_end.width #=> :large
    #
    # @api public
    class DrawingLineEnd
      include MetadataRecord

      value_attributes :type, :width, :length

      # Kind (+:none+, +:triangle+, +:stealth+, +:diamond+, +:oval+, +:arrow+), or nil.
      attr_reader :type #: (Symbol | String)?
      # Width (+:small+, +:medium+, +:large+), or nil.
      attr_reader :width #: (Symbol | String)?
      # Length (+:small+, +:medium+, +:large+), or nil.
      attr_reader :length #: (Symbol | String)?

      # @param type [Symbol, String, nil] Kind; an OOXML name becomes its Symbol, as for the other two.
      # @param width [Symbol, String, nil] Width.
      # @param length [Symbol, String, nil] Length.
      #: (?type: (Symbol | String)?, ?width: (Symbol | String)?, ?length: (Symbol | String)?) -> void
      def initialize(type: nil, width: nil, length: nil)
        @type = Enums.from_xml(:line_end_type, type)
        @width = Enums.from_xml(:line_end_size, width)
        @length = Enums.from_xml(:line_end_size, length)
        freeze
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

      END_NAMES = { type: :type, w: :width, len: :length }.freeze
      DASH_STOP_NAMES = { d: :dash, sp: :space }.freeze
      private_constant :END_NAMES, :DASH_STOP_NAMES

      # Color of the line, or nil.
      attr_reader :color #: Elements::DrawingColor?
      # Width in points, or nil.
      attr_reader :width #: Float?
      # Preset dash, such as +:dash+ or +:system_dot+, or nil.
      attr_reader :dash #: (Symbol | String)?
      # Custom dash: its dashes in their order, or nil for a line that has the preset dash. An empty list is a custom dash without a dash.
      attr_reader :custom_dash #: Array[Elements::DrawingDashStop]?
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
      # Decoration at the start of the line, or nil.
      attr_reader :head_end #: Elements::DrawingLineEnd?
      # Decoration at the end of the line, or nil.
      attr_reader :tail_end #: Elements::DrawingLineEnd?

      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the line.
      # @param none [Boolean, nil] true for a part that has no line.
      # @param width [Numeric, nil] Width in points; kept as a Float.
      # @param dash [Symbol, String, nil] Preset dash; an OOXML name such as "sysDash" becomes its Symbol.
      # @param custom_dash [Array<Elements::DrawingDashStop, Hash>, nil] Custom dash, each stop an object or
      #   <tt>{ dash:, space: }</tt> in percent.
      # @param cap [Symbol, String, nil] Cap of the ends of the line.
      # @param compound [Symbol, String, nil] Compound type.
      # @param alignment [Symbol, String, nil] Alignment of the line on the edge of the part.
      # @param join [Symbol, String, nil] Join of two segments.
      # @param miter_limit [Numeric, nil] Limit of a miter join in percent; kept as a Float.
      # @param head_end [Elements::DrawingLineEnd, Hash, nil] Decoration at the start of the line, an object or
      #   <tt>{ type:, width:, length: }</tt>.
      # @param tail_end [Elements::DrawingLineEnd, Hash, nil] Decoration at the end of the line, in the same form.
      # @raise [ArgumentError] If +color+ is not a color, +custom_dash+ is not an Array of such
      #   parts, or an end is not such a part.
      #: (?color: untyped, ?none: bool?, ?width: Numeric?, ?dash: (Symbol | String)?, ?custom_dash: Array[Elements::DrawingDashStop | Hash[Symbol, untyped]]?, ?cap: (Symbol | String)?, ?compound: (Symbol | String)?, ?alignment: (Symbol | String)?, ?join: (Symbol | String)?, ?miter_limit: Numeric?, ?head_end: (Elements::DrawingLineEnd | Hash[Symbol, untyped])?, ?tail_end: (Elements::DrawingLineEnd | Hash[Symbol, untyped])?) -> void
      def initialize(color: nil, none: nil, width: nil, dash: nil, custom_dash: nil, cap: nil, compound: nil, alignment: nil, join: nil, miter_limit: nil, head_end: nil, tail_end: nil)
        @color = DrawingColor.normalize(color)
        @none = none
        @width = MetadataRecord.float(width)
        @dash = Enums.from_xml(:line_dash, dash)
        @custom_dash = MetadataRecord.parts(DrawingDashStop, :custom_dash, custom_dash)
        @cap = Enums.from_xml(:line_cap, cap)
        @compound = Enums.from_xml(:line_compound, compound)
        @alignment = Enums.from_xml(:line_alignment, alignment)
        @join = Enums.from_xml(:line_join, join)
        @miter_limit = MetadataRecord.float(miter_limit)
        @head_end = MetadataRecord.part(DrawingLineEnd, :head_end, head_end)
        @tail_end = MetadataRecord.part(DrawingLineEnd, :tail_end, tail_end)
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

      # Returns the line a part holds in the units and tokens of DrawingML, or nil for a part
      # that holds none. The line is the one the writer writes: a part that has no line gives a
      # line with +none+ and without a color, a custom dash takes the place of a preset dash, and a limit is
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
        parts = {
          none: (true if none),
          color: (DrawingColor.from_ooxml(color, alpha: alpha, transforms: transforms) unless none),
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

    # An outer shadow: the shadow a shape, or its text, throws on what is behind it.
    #
    # @example
    #   shadow = Elements::DrawingOuterShadow.new(blur_radius: 4, distance: 3, direction: 45, color: { rgb: "000000", alpha: 40 })
    #   shadow.distance    #=> 3.0
    #   shadow.color.alpha #=> 40.0
    #
    # @api public
    class DrawingOuterShadow
      include MetadataRecord

      value_attributes :blur_radius, :distance, :direction, :alignment, :rotate_with_shape, :color

      # Radius of the blur in points, or nil.
      attr_reader :blur_radius #: Float?
      # Distance of the shadow in points, or nil.
      attr_reader :distance #: Float?
      # Direction of the shadow in degrees, clockwise from the right, or nil.
      attr_reader :direction #: Float?
      # Point of the shape the shadow is aligned to, such as +:top_left+ or +:center+, or nil.
      attr_reader :alignment #: (Symbol | String)?
      # Color of the shadow, or nil.
      attr_reader :color #: Elements::DrawingColor?

      # @param blur_radius [Numeric, nil] Radius of the blur in points; kept as a Float.
      # @param distance [Numeric, nil] Distance of the shadow in points; kept as a Float.
      # @param direction [Numeric, nil] Direction of the shadow in degrees, clockwise from the right; kept as
      #   a Float.
      # @param alignment [Symbol, String, nil] Point of the shape the shadow is aligned to, such as
      #   +:top_left+ or +:center+; an OOXML name becomes its Symbol.
      # @param rotate_with_shape [Boolean, nil] Whether the shadow turns with the shape.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the shadow.
      # @raise [ArgumentError] If a color is not a color.
      #: (?blur_radius: Numeric?, ?distance: Numeric?, ?direction: Numeric?, ?alignment: (Symbol | String)?, ?rotate_with_shape: bool?, ?color: untyped) -> void
      def initialize(blur_radius: nil, distance: nil, direction: nil, alignment: nil, rotate_with_shape: nil, color: nil)
        @blur_radius = MetadataRecord.float(blur_radius)
        @distance = MetadataRecord.float(distance)
        @direction = MetadataRecord.float(direction)
        @alignment = Enums.from_xml(:rect_alignment, alignment)
        @rotate_with_shape = rotate_with_shape
        @color = DrawingColor.normalize(color)
        freeze
      end

      # Returns whether the shadow turns with the shape. true when nothing is given, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rotate_with_shape?
        @rotate_with_shape.nil? || @rotate_with_shape ? true : false
      end
    end

    # An inner shadow: the shadow the edge of a shape, or of its text, throws inside it.
    #
    # @example
    #   shadow = Elements::DrawingInnerShadow.new(blur_radius: 4, distance: 3, direction: 225, color: "000000")
    #   shadow.direction #=> 225.0
    #
    # @api public
    class DrawingInnerShadow
      include MetadataRecord

      value_attributes :blur_radius, :distance, :direction, :color

      # Radius of the blur in points, or nil.
      attr_reader :blur_radius #: Float?
      # Distance of the shadow in points, or nil.
      attr_reader :distance #: Float?
      # Direction of the shadow in degrees, clockwise from the right, or nil.
      attr_reader :direction #: Float?
      # Color of the shadow, or nil.
      attr_reader :color #: Elements::DrawingColor?

      # @param blur_radius [Numeric, nil] Radius of the blur in points; kept as a Float.
      # @param distance [Numeric, nil] Distance of the shadow in points; kept as a Float.
      # @param direction [Numeric, nil] Direction of the shadow in degrees, clockwise from the right; kept as
      #   a Float.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the shadow.
      # @raise [ArgumentError] If a color is not a color.
      #: (?blur_radius: Numeric?, ?distance: Numeric?, ?direction: Numeric?, ?color: untyped) -> void
      def initialize(blur_radius: nil, distance: nil, direction: nil, color: nil)
        @blur_radius = MetadataRecord.float(blur_radius)
        @distance = MetadataRecord.float(distance)
        @direction = MetadataRecord.float(direction)
        @color = DrawingColor.normalize(color)
        freeze
      end
    end

    # A glow around the edge of a shape or of its text.
    #
    # @example
    #   glow = Elements::DrawingGlow.new(radius: 5, color: { scheme: :accent1, alpha: 40 })
    #   glow.radius       #=> 5.0
    #   glow.color.scheme #=> :accent1
    #
    # @api public
    class DrawingGlow
      include MetadataRecord

      value_attributes :radius, :color

      # Radius of the glow in points, or nil.
      attr_reader :radius #: Float?
      # Color of the glow, or nil.
      attr_reader :color #: Elements::DrawingColor?

      # @param radius [Numeric, nil] Radius of the glow in points; kept as a Float.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the glow.
      # @raise [ArgumentError] If a color is not a color.
      #: (?radius: Numeric?, ?color: untyped) -> void
      def initialize(radius: nil, color: nil)
        @radius = MetadataRecord.float(radius)
        @color = DrawingColor.normalize(color)
        freeze
      end
    end

    # A soft edge: the edge of a shape, or of its text, fades out.
    #
    # @example
    #   Elements::DrawingSoftEdge.new(radius: 2).radius #=> 2.0
    #
    # @api public
    class DrawingSoftEdge
      include MetadataRecord

      value_attributes :radius

      # Width of the edge that fades out in points, or nil.
      attr_reader :radius #: Float?

      # @param radius [Numeric, nil] Width of the edge that fades out in points; kept as a Float.
      #: (?radius: Numeric?) -> void
      def initialize(radius: nil)
        @radius = MetadataRecord.float(radius)
        freeze
      end
    end

    # A reflection of a shape or of its text.
    #
    # @example
    #   reflection = Elements::DrawingReflection.new(start_alpha: 50, end_alpha: 0, direction: 90, scale_y: -100)
    #   reflection.start_alpha #=> 50.0
    #   reflection.scale_y     #=> -100.0
    #
    # @api public
    class DrawingReflection
      include MetadataRecord

      value_attributes(
        :blur_radius, :start_alpha, :end_alpha, :distance, :direction, :fade_direction, :scale_x, :scale_y, :skew_x,
        :skew_y, :alignment, :rotate_with_shape
      )

      # Radius of the blur in points, or nil.
      attr_reader :blur_radius #: Float?
      # Opacity at the start of the reflection in percent, or nil.
      attr_reader :start_alpha #: Float?
      # Opacity at the end of the reflection in percent, or nil.
      attr_reader :end_alpha #: Float?
      # Distance of the reflection in points, or nil.
      attr_reader :distance #: Float?
      # Direction of the reflection in degrees, or nil.
      attr_reader :direction #: Float?
      # Direction in which the reflection fades in degrees, or nil.
      attr_reader :fade_direction #: Float?
      # Horizontal scale in percent, or nil.
      attr_reader :scale_x #: Float?
      # Vertical scale in percent; a negative one mirrors, or nil.
      attr_reader :scale_y #: Float?
      # Horizontal skew in degrees, or nil.
      attr_reader :skew_x #: Float?
      # Vertical skew in degrees, or nil.
      attr_reader :skew_y #: Float?
      # Point of the shape the reflection is aligned to, such as +:bottom_left+, or nil.
      attr_reader :alignment #: (Symbol | String)?

      # @param blur_radius [Numeric, nil] Radius of the blur in points; kept as a Float.
      # @param start_alpha [Numeric, nil] Opacity at the start of the reflection in percent; kept as a Float.
      # @param end_alpha [Numeric, nil] Opacity at the end of the reflection in percent; kept as a Float.
      # @param distance [Numeric, nil] Distance of the reflection in points; kept as a Float.
      # @param direction [Numeric, nil] Direction of the reflection in degrees; kept as a Float.
      # @param fade_direction [Numeric, nil] Direction in which the reflection fades in degrees; kept as a
      #   Float.
      # @param scale_x [Numeric, nil] Horizontal scale in percent; kept as a Float.
      # @param scale_y [Numeric, nil] Vertical scale in percent; a negative one mirrors; kept as a Float.
      # @param skew_x [Numeric, nil] Horizontal skew in degrees; kept as a Float.
      # @param skew_y [Numeric, nil] Vertical skew in degrees; kept as a Float.
      # @param alignment [Symbol, String, nil] Point of the shape the reflection is aligned to, such as
      #   +:bottom_left+; an OOXML name becomes its Symbol.
      # @param rotate_with_shape [Boolean, nil] Whether the reflection turns with the shape.
      #: (?blur_radius: Numeric?, ?start_alpha: Numeric?, ?end_alpha: Numeric?, ?distance: Numeric?, ?direction: Numeric?, ?fade_direction: Numeric?, ?scale_x: Numeric?, ?scale_y: Numeric?, ?skew_x: Numeric?, ?skew_y: Numeric?, ?alignment: (Symbol | String)?, ?rotate_with_shape: bool?) -> void
      def initialize(blur_radius: nil, start_alpha: nil, end_alpha: nil, distance: nil, direction: nil, fade_direction: nil, scale_x: nil, scale_y: nil, skew_x: nil, skew_y: nil, alignment: nil, rotate_with_shape: nil)
        @blur_radius = MetadataRecord.float(blur_radius)
        @start_alpha = MetadataRecord.float(start_alpha)
        @end_alpha = MetadataRecord.float(end_alpha)
        @distance = MetadataRecord.float(distance)
        @direction = MetadataRecord.float(direction)
        @fade_direction = MetadataRecord.float(fade_direction)
        @scale_x = MetadataRecord.float(scale_x)
        @scale_y = MetadataRecord.float(scale_y)
        @skew_x = MetadataRecord.float(skew_x)
        @skew_y = MetadataRecord.float(skew_y)
        @alignment = Enums.from_xml(:rect_alignment, alignment)
        @rotate_with_shape = rotate_with_shape
        freeze
      end

      # Returns whether the reflection turns with the shape. true when nothing is given, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rotate_with_shape?
        @rotate_with_shape.nil? || @rotate_with_shape ? true : false
      end
    end

    # A blur of a whole shape or of its text.
    #
    # @example
    #   Elements::DrawingBlur.new(radius: 3, grow: false).radius #=> 3.0
    #
    # @api public
    class DrawingBlur
      include MetadataRecord

      value_attributes :radius, :grow

      # Radius of the blur in points, or nil.
      attr_reader :radius #: Float?

      # @param radius [Numeric, nil] Radius of the blur in points; kept as a Float.
      # @param grow [Boolean, nil] Whether the bounds of the part grow with the blur.
      #: (?radius: Numeric?, ?grow: bool?) -> void
      def initialize(radius: nil, grow: nil)
        @radius = MetadataRecord.float(radius)
        @grow = grow
        freeze
      end

      # Returns whether the bounds of the part grow with the blur. true when nothing is given, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def grow?
        @grow.nil? || @grow ? true : false
      end
    end

    # The effects of a shape or of its text.
    #
    # @example
    #   effects = Elements::DrawingEffects.new(glow: { radius: 5, color: "FFC000" }, soft_edge: { radius: 2 })
    #   effects.glow.radius  #=> 5.0
    #   effects.outer_shadow #=> nil
    #
    # @api public
    class DrawingEffects
      include MetadataRecord

      value_attributes :blur, :glow, :inner_shadow, :outer_shadow, :reflection, :soft_edge

      # Blur, or nil.
      attr_reader :blur #: Elements::DrawingBlur?
      # Glow, or nil.
      attr_reader :glow #: Elements::DrawingGlow?
      # Inner shadow, or nil.
      attr_reader :inner_shadow #: Elements::DrawingInnerShadow?
      # Outer shadow, or nil.
      attr_reader :outer_shadow #: Elements::DrawingOuterShadow?
      # Reflection, or nil.
      attr_reader :reflection #: Elements::DrawingReflection?
      # Soft edge, or nil.
      attr_reader :soft_edge #: Elements::DrawingSoftEdge?

      # @param blur [Elements::DrawingBlur, Hash, nil] Blur.
      # @param glow [Elements::DrawingGlow, Hash, nil] Glow.
      # @param inner_shadow [Elements::DrawingInnerShadow, Hash, nil] Inner shadow.
      # @param outer_shadow [Elements::DrawingOuterShadow, Hash, nil] Outer shadow.
      # @param reflection [Elements::DrawingReflection, Hash, nil] Reflection.
      # @param soft_edge [Elements::DrawingSoftEdge, Hash, nil] Soft edge.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?blur: untyped, ?glow: untyped, ?inner_shadow: untyped, ?outer_shadow: untyped, ?reflection: untyped, ?soft_edge: untyped) -> void
      def initialize(blur: nil, glow: nil, inner_shadow: nil, outer_shadow: nil, reflection: nil, soft_edge: nil)
        @blur = MetadataRecord.part(DrawingBlur, :blur, blur)
        @glow = MetadataRecord.part(DrawingGlow, :glow, glow)
        @inner_shadow = MetadataRecord.part(DrawingInnerShadow, :inner_shadow, inner_shadow)
        @outer_shadow = MetadataRecord.part(DrawingOuterShadow, :outer_shadow, outer_shadow)
        @reflection = MetadataRecord.part(DrawingReflection, :reflection, reflection)
        @soft_edge = MetadataRecord.part(DrawingSoftEdge, :soft_edge, soft_edge)
        freeze
      end
    end

    # The font of the text of a shape, and the other properties of its characters.
    #
    # @example
    #   font = Elements::DrawingFont.new(name: "Arial", size: 10.5, bold: true, color: { scheme: :accent1 })
    #   font.size         #=> 10.5
    #   font.bold?        #=> true
    #   font.color.scheme #=> :accent1
    #
    # @api public
    class DrawingFont
      include MetadataRecord

      value_attributes(
        :bold, :italic, :size, :underline, :strike, :baseline, :spacing, :kerning, :capitals, :language,
        :alternative_language, :no_proof, :normalize_height, :kumimoji, :dirty, :smart_tag_clean, :error, :bookmark,
        :color, :highlight, :name, :east_asian_font, :complex_script_font, :symbol_font, :underline_line_follows_text,
        :underline_fill_follows_text, :line, :effects
      )

      # Size in points, or nil.
      attr_reader :size #: Float?
      # Underline, such as +:single+ or +:wavy_double+, or nil.
      attr_reader :underline #: (Symbol | String)?
      # Strikethrough (+:no_strike+, +:single_strike+, +:double_strike+), or nil.
      attr_reader :strike #: (Symbol | String)?
      # Distance from the baseline in percent of the size: positive for superscript, negative for subscript,
      # or nil.
      attr_reader :baseline #: Float?
      # Spacing between the characters in points, or nil.
      attr_reader :spacing #: Float?
      # Smallest size at which pairs of characters are kerned, in points, or nil.
      attr_reader :kerning #: Float?
      # Capitals (+:none+, +:small+, +:all+), or nil.
      attr_reader :capitals #: (Symbol | String)?
      # Language of the text, such as "en-US", or nil.
      attr_reader :language #: String?
      # Language of the user interface that shows the text, or nil.
      attr_reader :alternative_language #: String?
      # Target of a bookmark link, or nil.
      attr_reader :bookmark #: String?
      # Color of the text, or nil.
      attr_reader :color #: Elements::DrawingColor?
      # Color behind the text, or nil.
      attr_reader :highlight #: Elements::DrawingColor?
      # Typeface name of Latin text, or nil.
      attr_reader :name #: String?
      # Typeface name of East Asian text, or nil.
      attr_reader :east_asian_font #: String?
      # Typeface name of complex script text, or nil.
      attr_reader :complex_script_font #: String?
      # Typeface name of symbols, or nil.
      attr_reader :symbol_font #: String?
      # Outline of the characters, or nil.
      attr_reader :line #: Elements::DrawingLine?
      # Effects of the text, or nil.
      attr_reader :effects #: Elements::DrawingEffects?

      # @param bold [Boolean, nil] Whether the text is bold.
      # @param italic [Boolean, nil] Whether the text is italic.
      # @param size [Numeric, nil] Size in points; kept as a Float.
      # @param underline [Symbol, String, nil] Underline, such as +:single+ or +:wavy_double+; an OOXML name
      #   becomes its Symbol.
      # @param strike [Symbol, String, nil] Strikethrough (+:no_strike+, +:single_strike+, +:double_strike+);
      #   an OOXML name becomes its Symbol.
      # @param baseline [Numeric, nil] Distance from the baseline in percent of the size: positive for
      #   superscript, negative for subscript; kept as a Float.
      # @param spacing [Numeric, nil] Spacing between the characters in points; kept as a Float.
      # @param kerning [Numeric, nil] Smallest size at which pairs of characters are kerned, in points; kept
      #   as a Float.
      # @param capitals [Symbol, String, nil] Capitals (+:none+, +:small+, +:all+); an OOXML name becomes its
      #   Symbol.
      # @param language [String, nil] Language of the text, such as "en-US".
      # @param alternative_language [String, nil] Language of the user interface that shows the text.
      # @param no_proof [Boolean, nil] Whether the text is left out of spell checking.
      # @param normalize_height [Boolean, nil] Whether the characters are drawn at one height.
      # @param kumimoji [Boolean, nil] Whether numbers in vertical text run horizontally.
      # @param dirty [Boolean, nil] Whether the text has changed since it was last checked.
      # @param smart_tag_clean [Boolean, nil] Whether the text has been checked for smart tags.
      # @param error [Boolean, nil] Whether the text has a spelling error.
      # @param bookmark [String, nil] Target of a bookmark link.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the text.
      # @param highlight [Elements::DrawingColor, Hash, String, nil] Color behind the text.
      # @param name [String, nil] Typeface name of Latin text.
      # @param east_asian_font [String, nil] Typeface name of East Asian text.
      # @param complex_script_font [String, nil] Typeface name of complex script text.
      # @param symbol_font [String, nil] Typeface name of symbols.
      # @param underline_line_follows_text [Boolean, nil] Whether the line of the underline follows the line
      #   of the text.
      # @param underline_fill_follows_text [Boolean, nil] Whether the fill of the underline follows the fill
      #   of the text.
      # @param line [Elements::DrawingLine, Hash, nil] Outline of the characters.
      # @param effects [Elements::DrawingEffects, Hash, nil] Effects of the text.
      # @raise [ArgumentError] If a color is not a color, or a part is neither its class, a Hash of its keywords, nor nil.
      #: (?bold: bool?, ?italic: bool?, ?size: Numeric?, ?underline: (Symbol | String)?, ?strike: (Symbol | String)?, ?baseline: Numeric?, ?spacing: Numeric?, ?kerning: Numeric?, ?capitals: (Symbol | String)?, ?language: String?, ?alternative_language: String?, ?no_proof: bool?, ?normalize_height: bool?, ?kumimoji: bool?, ?dirty: bool?, ?smart_tag_clean: bool?, ?error: bool?, ?bookmark: String?, ?color: untyped, ?highlight: untyped, ?name: String?, ?east_asian_font: String?, ?complex_script_font: String?, ?symbol_font: String?, ?underline_line_follows_text: bool?, ?underline_fill_follows_text: bool?, ?line: untyped, ?effects: untyped) -> void
      def initialize(bold: nil, italic: nil, size: nil, underline: nil, strike: nil, baseline: nil, spacing: nil, kerning: nil, capitals: nil, language: nil, alternative_language: nil, no_proof: nil, normalize_height: nil, kumimoji: nil, dirty: nil, smart_tag_clean: nil, error: nil, bookmark: nil, color: nil, highlight: nil, name: nil, east_asian_font: nil, complex_script_font: nil, symbol_font: nil, underline_line_follows_text: nil, underline_fill_follows_text: nil, line: nil, effects: nil)
        @bold = bold
        @italic = italic
        @size = MetadataRecord.float(size)
        @underline = Enums.from_xml(:text_underline, underline)
        @strike = Enums.from_xml(:text_strike, strike)
        @baseline = MetadataRecord.float(baseline)
        @spacing = MetadataRecord.float(spacing)
        @kerning = MetadataRecord.float(kerning)
        @capitals = Enums.from_xml(:text_capitals, capitals)
        @language = language
        @alternative_language = alternative_language
        @no_proof = no_proof
        @normalize_height = normalize_height
        @kumimoji = kumimoji
        @dirty = dirty
        @smart_tag_clean = smart_tag_clean
        @error = error
        @bookmark = bookmark
        @color = DrawingColor.normalize(color)
        @highlight = DrawingColor.normalize(highlight)
        @name = name
        @east_asian_font = east_asian_font
        @complex_script_font = complex_script_font
        @symbol_font = symbol_font
        @underline_line_follows_text = underline_line_follows_text
        @underline_fill_follows_text = underline_fill_follows_text
        @line = MetadataRecord.part(DrawingLine, :line, line)
        @effects = MetadataRecord.part(DrawingEffects, :effects, effects)
        freeze
      end

      # Returns whether the text is bold.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bold?
        @bold ? true : false
      end

      # Returns whether the text is italic.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def italic?
        @italic ? true : false
      end

      # Returns whether the text is left out of spell checking.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_proof?
        @no_proof ? true : false
      end

      # Returns whether the characters are drawn at one height.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def normalize_height?
        @normalize_height ? true : false
      end

      # Returns whether numbers in vertical text run horizontally.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def kumimoji?
        @kumimoji ? true : false
      end

      # Returns whether the text has changed since it was last checked. true when nothing is given, as in
      # ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def dirty?
        @dirty.nil? || @dirty ? true : false
      end

      # Returns whether the text has been checked for smart tags. true when nothing is given, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def smart_tag_clean?
        @smart_tag_clean.nil? || @smart_tag_clean ? true : false
      end

      # Returns whether the text has a spelling error.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def error?
        @error ? true : false
      end

      # Returns whether the line of the underline follows the line of the text.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def underline_line_follows_text?
        @underline_line_follows_text ? true : false
      end

      # Returns whether the fill of the underline follows the fill of the text.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def underline_fill_follows_text?
        @underline_fill_follows_text ? true : false
      end
    end

    # The insets of a text body: the distances between the edges of the shape and its text.
    #
    # @example
    #   Elements::DrawingInsets.new(left: 7.2, right: 7.2).left #=> 7.2
    #
    # @api public
    class DrawingInsets
      include MetadataRecord

      value_attributes :left, :top, :right, :bottom

      # Left inset in points, or nil.
      attr_reader :left #: Float?
      # Top inset in points, or nil.
      attr_reader :top #: Float?
      # Right inset in points, or nil.
      attr_reader :right #: Float?
      # Bottom inset in points, or nil.
      attr_reader :bottom #: Float?

      # @param left [Numeric, nil] Left inset in points; kept as a Float.
      # @param top [Numeric, nil] Top inset in points; kept as a Float.
      # @param right [Numeric, nil] Right inset in points; kept as a Float.
      # @param bottom [Numeric, nil] Bottom inset in points; kept as a Float.
      #: (?left: Numeric?, ?top: Numeric?, ?right: Numeric?, ?bottom: Numeric?) -> void
      def initialize(left: nil, top: nil, right: nil, bottom: nil)
        @left = MetadataRecord.float(left)
        @top = MetadataRecord.float(top)
        @right = MetadataRecord.float(right)
        @bottom = MetadataRecord.float(bottom)
        freeze
      end
    end

    # How a text and its shape are fitted to each other.
    #
    # @example
    #   autofit = Elements::DrawingAutofit.new(type: :normal, font_scale: 90)
    #   autofit.type       #=> :normal
    #   autofit.font_scale #=> 90.0
    #
    # @api public
    class DrawingAutofit
      include MetadataRecord

      value_attributes :type, :font_scale, :line_spacing_reduction

      # Kind: +:none+ for no fitting, +:normal+ for a text that shrinks, +:shape+ for a shape that grows, or
      # nil.
      attr_reader :type #: (Symbol | String)?
      # Scale of the font of a text that shrinks in percent, or nil.
      attr_reader :font_scale #: Float?
      # Reduction of the line spacing of a text that shrinks in percent, or nil.
      attr_reader :line_spacing_reduction #: Float?

      # @param type [Symbol, String, nil] Kind: +:none+ for no fitting, +:normal+ for a text that shrinks,
      #   +:shape+ for a shape that grows; an OOXML name becomes its Symbol.
      # @param font_scale [Numeric, nil] Scale of the font of a text that shrinks in percent; kept as a Float.
      # @param line_spacing_reduction [Numeric, nil] Reduction of the line spacing of a text that shrinks in
      #   percent; kept as a Float.
      #: (?type: (Symbol | String)?, ?font_scale: Numeric?, ?line_spacing_reduction: Numeric?) -> void
      def initialize(type: nil, font_scale: nil, line_spacing_reduction: nil)
        @type = Enums.from_xml(:text_autofit_type, type)
        @font_scale = MetadataRecord.float(font_scale)
        @line_spacing_reduction = MetadataRecord.float(line_spacing_reduction)
        freeze
      end
    end

    # A warp that bends the text of a shape.
    #
    # @example
    #   Elements::DrawingTextWarp.new(preset: :text_arch_up).preset #=> :text_arch_up
    #
    # @api public
    class DrawingTextWarp
      include MetadataRecord

      value_attributes :preset

      # Preset warp, such as +:text_arch_up+ or +:text_wave1+, or nil. A name that is not in the schema is
      # kept as the String a file gave.
      attr_reader :preset #: (Symbol | String)?

      # @param preset [Symbol, String, nil] Preset warp, such as +:text_arch_up+ or +:text_wave1+; an OOXML
      #   name becomes its Symbol.
      #: (?preset: (Symbol | String)?) -> void
      def initialize(preset: nil)
        @preset = Enums.from_xml(:text_warp_preset, preset)
        freeze
      end
    end

    # The properties of the text body of a shape: how the text is placed in the shape.
    #
    # @example
    #   body = Elements::DrawingTextBody.new(anchor: :center, insets: { left: 7.2, right: 7.2 }, autofit: { type: :shape })
    #   body.anchor       #=> :center
    #   body.insets.left  #=> 7.2
    #   body.autofit.type #=> :shape
    #
    # @api public
    class DrawingTextBody
      include MetadataRecord

      value_attributes(
        :rotation, :wrap, :anchor, :anchor_center, :vertical_overflow, :horizontal_overflow,
        :spacing_first_last_paragraph, :column_count, :column_spacing, :rtl_columns, :from_word_art, :upright,
        :compatible_line_spacing, :force_anti_alias, :vertical, :insets, :warp, :autofit
      )

      # Rotation of the text in degrees, added to the one of the shape, or nil.
      attr_reader :rotation #: Float?
      # Wrapping (+:none+, +:square+), or nil.
      attr_reader :wrap #: (Symbol | String)?
      # Vertical alignment (+:top+, +:center+, +:bottom+, +:justify+, +:distributed+), or nil.
      attr_reader :anchor #: (Symbol | String)?
      # What happens to text that is too high (+:overflow+, +:ellipsis+, +:clip+), or nil.
      attr_reader :vertical_overflow #: (Symbol | String)?
      # What happens to text that is too wide (+:overflow+, +:clip+), or nil.
      attr_reader :horizontal_overflow #: (Symbol | String)?
      # Number of text columns, or nil.
      attr_reader :column_count #: Integer?
      # Space between text columns in points, or nil.
      attr_reader :column_spacing #: Float?
      # Direction of the text, such as +:horizontal+, +:vertical270+, or +:east_asian_vertical+, or nil.
      attr_reader :vertical #: (Symbol | String)?
      # Insets, or nil.
      attr_reader :insets #: Elements::DrawingInsets?
      # Warp, or nil.
      attr_reader :warp #: Elements::DrawingTextWarp?
      # Autofit, or nil.
      attr_reader :autofit #: Elements::DrawingAutofit?

      # @param rotation [Numeric, nil] Rotation of the text in degrees, added to the one of the shape; kept as
      #   a Float.
      # @param wrap [Symbol, String, nil] Wrapping (+:none+, +:square+); an OOXML name becomes its Symbol.
      # @param anchor [Symbol, String, nil] Vertical alignment (+:top+, +:center+, +:bottom+, +:justify+,
      #   +:distributed+); an OOXML name becomes its Symbol.
      # @param anchor_center [Boolean, nil] Whether the text box is centered horizontally.
      # @param vertical_overflow [Symbol, String, nil] What happens to text that is too high (+:overflow+,
      #   +:ellipsis+, +:clip+); an OOXML name becomes its Symbol.
      # @param horizontal_overflow [Symbol, String, nil] What happens to text that is too wide (+:overflow+,
      #   +:clip+); an OOXML name becomes its Symbol.
      # @param spacing_first_last_paragraph [Boolean, nil] Whether the space before the first and after the
      #   last paragraph is kept.
      # @param column_count [Integer, nil] Number of text columns.
      # @param column_spacing [Numeric, nil] Space between text columns in points; kept as a Float.
      # @param rtl_columns [Boolean, nil] Whether the columns run from right to left.
      # @param from_word_art [Boolean, nil] Whether the text was converted from WordArt.
      # @param upright [Boolean, nil] Whether the text stays upright when the shape turns.
      # @param compatible_line_spacing [Boolean, nil] Whether the line spacing is computed in the simplified
      #   way.
      # @param force_anti_alias [Boolean, nil] Whether the text is always drawn with anti-aliasing.
      # @param vertical [Symbol, String, nil] Direction of the text, such as +:horizontal+, +:vertical270+, or
      #   +:east_asian_vertical+; an OOXML name becomes its Symbol.
      # @param insets [Elements::DrawingInsets, Hash, nil] Insets.
      # @param warp [Elements::DrawingTextWarp, Hash, nil] Warp.
      # @param autofit [Elements::DrawingAutofit, Hash, nil] Autofit.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?rotation: Numeric?, ?wrap: (Symbol | String)?, ?anchor: (Symbol | String)?, ?anchor_center: bool?, ?vertical_overflow: (Symbol | String)?, ?horizontal_overflow: (Symbol | String)?, ?spacing_first_last_paragraph: bool?, ?column_count: Integer?, ?column_spacing: Numeric?, ?rtl_columns: bool?, ?from_word_art: bool?, ?upright: bool?, ?compatible_line_spacing: bool?, ?force_anti_alias: bool?, ?vertical: (Symbol | String)?, ?insets: untyped, ?warp: untyped, ?autofit: untyped) -> void
      def initialize(rotation: nil, wrap: nil, anchor: nil, anchor_center: nil, vertical_overflow: nil, horizontal_overflow: nil, spacing_first_last_paragraph: nil, column_count: nil, column_spacing: nil, rtl_columns: nil, from_word_art: nil, upright: nil, compatible_line_spacing: nil, force_anti_alias: nil, vertical: nil, insets: nil, warp: nil, autofit: nil)
        @rotation = MetadataRecord.float(rotation)
        @wrap = Enums.from_xml(:text_wrap, wrap)
        @anchor = Enums.from_xml(:text_anchor, anchor)
        @anchor_center = anchor_center
        @vertical_overflow = Enums.from_xml(:text_vertical_overflow, vertical_overflow)
        @horizontal_overflow = Enums.from_xml(:text_horizontal_overflow, horizontal_overflow)
        @spacing_first_last_paragraph = spacing_first_last_paragraph
        @column_count = column_count
        @column_spacing = MetadataRecord.float(column_spacing)
        @rtl_columns = rtl_columns
        @from_word_art = from_word_art
        @upright = upright
        @compatible_line_spacing = compatible_line_spacing
        @force_anti_alias = force_anti_alias
        @vertical = Enums.from_xml(:text_direction, vertical)
        @insets = MetadataRecord.part(DrawingInsets, :insets, insets)
        @warp = MetadataRecord.part(DrawingTextWarp, :warp, warp)
        @autofit = MetadataRecord.part(DrawingAutofit, :autofit, autofit)
        freeze
      end

      # Returns whether the text box is centered horizontally.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def anchor_center?
        @anchor_center ? true : false
      end

      # Returns whether the space before the first and after the last paragraph is kept.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def spacing_first_last_paragraph?
        @spacing_first_last_paragraph ? true : false
      end

      # Returns whether the columns run from right to left.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rtl_columns?
        @rtl_columns ? true : false
      end

      # Returns whether the text was converted from WordArt.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def from_word_art?
        @from_word_art ? true : false
      end

      # Returns whether the text stays upright when the shape turns.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def upright?
        @upright ? true : false
      end

      # Returns whether the line spacing is computed in the simplified way.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def compatible_line_spacing?
        @compatible_line_spacing ? true : false
      end

      # Returns whether the text is always drawn with anti-aliasing.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def force_anti_alias?
        @force_anti_alias ? true : false
      end
    end

    # The spacing of a paragraph: the height of its lines and the space before and after it, each in points or
    # in percent.
    #
    # @example
    #   spacing = Elements::DrawingSpacing.new(line_percent: 150, before: 6)
    #   spacing.line_percent #=> 150.0
    #   spacing.before       #=> 6.0
    #
    # @api public
    class DrawingSpacing
      include MetadataRecord

      value_attributes :line, :line_percent, :before, :before_percent, :after, :after_percent

      # Height of a line in points, or nil.
      attr_reader :line #: Float?
      # Height of a line in percent, or nil.
      attr_reader :line_percent #: Float?
      # Space before the paragraph in points, or nil.
      attr_reader :before #: Float?
      # Space before the paragraph in percent of a line, or nil.
      attr_reader :before_percent #: Float?
      # Space after the paragraph in points, or nil.
      attr_reader :after #: Float?
      # Space after the paragraph in percent of a line, or nil.
      attr_reader :after_percent #: Float?

      # @param line [Numeric, nil] Height of a line in points; kept as a Float.
      # @param line_percent [Numeric, nil] Height of a line in percent; kept as a Float.
      # @param before [Numeric, nil] Space before the paragraph in points; kept as a Float.
      # @param before_percent [Numeric, nil] Space before the paragraph in percent of a line; kept as a Float.
      # @param after [Numeric, nil] Space after the paragraph in points; kept as a Float.
      # @param after_percent [Numeric, nil] Space after the paragraph in percent of a line; kept as a Float.
      #: (?line: Numeric?, ?line_percent: Numeric?, ?before: Numeric?, ?before_percent: Numeric?, ?after: Numeric?, ?after_percent: Numeric?) -> void
      def initialize(line: nil, line_percent: nil, before: nil, before_percent: nil, after: nil, after_percent: nil)
        @line = MetadataRecord.float(line)
        @line_percent = MetadataRecord.float(line_percent)
        @before = MetadataRecord.float(before)
        @before_percent = MetadataRecord.float(before_percent)
        @after = MetadataRecord.float(after)
        @after_percent = MetadataRecord.float(after_percent)
        freeze
      end
    end

    # A value that changes the outline of the preset of a shape, such as how round its corners are.
    #
    # @example
    #   value = Elements::DrawingAdjustValue.new(name: "adj", formula: "val 25000")
    #   value.name    #=> "adj"
    #   value.formula #=> "val 25000"
    #
    # @api public
    class DrawingAdjustValue
      include MetadataRecord

      value_attributes :name, :formula

      # Name of the value in the preset, or nil.
      attr_reader :name #: String?
      # Formula of the value, such as +"val 25000"+, or nil.
      attr_reader :formula #: String?

      # @param name [String, nil] Name of the value in the preset.
      # @param formula [String, nil] Formula of the value, such as +"val 25000"+.
      #: (?name: String?, ?formula: String?) -> void
      def initialize(name: nil, formula: nil)
        @name = name
        @formula = formula
        freeze
      end
    end

    # A tab stop of a paragraph.
    #
    # @example
    #   stop = Elements::DrawingTabStop.new(position: 72, alignment: :right)
    #   stop.position  #=> 72.0
    #   stop.alignment #=> :right
    #
    # @api public
    class DrawingTabStop
      include MetadataRecord

      value_attributes :position, :alignment

      # Position in points, or nil.
      attr_reader :position #: Float?
      # Alignment of the text at the stop (+:left+, +:center+, +:right+, +:decimal+), or nil.
      attr_reader :alignment #: (Symbol | String)?

      # @param position [Numeric, nil] Position in points; kept as a Float.
      # @param alignment [Symbol, String, nil] Alignment of the text at the stop (+:left+, +:center+,
      #   +:right+, +:decimal+); an OOXML name becomes its Symbol.
      #: (?position: Numeric?, ?alignment: (Symbol | String)?) -> void
      def initialize(position: nil, alignment: nil)
        @position = MetadataRecord.float(position)
        @alignment = Enums.from_xml(:text_tab_alignment, alignment)
        freeze
      end
    end

    # The bullet of a paragraph.
    #
    # @example
    #   bullet = Elements::DrawingBullet.new(type: :auto_number, auto_type: :arabic_period, start_at: 3)
    #   bullet.type      #=> :auto_number
    #   bullet.auto_type #=> :arabic_period
    #
    # @api public
    class DrawingBullet
      include MetadataRecord

      value_attributes :type, :character, :auto_type, :start_at, :color, :size, :size_percent, :font_name

      # Kind: +:none+, +:character+, or +:auto_number+, or nil.
      attr_reader :type #: (Symbol | String)?
      # Character of a bullet of the kind +:character+, or nil.
      attr_reader :character #: String?
      # Numbering scheme of a bullet of the kind +:auto_number+, such as +:arabic_period+, or nil. A name that
      # is not in the schema is kept as the String a file gave.
      attr_reader :auto_type #: (Symbol | String)?
      # First number of a bullet of the kind +:auto_number+, or nil.
      attr_reader :start_at #: Integer?
      # Color of the bullet, or nil.
      attr_reader :color #: Elements::DrawingColor?
      # Size in points, or nil.
      attr_reader :size #: Float?
      # Size in percent of the text, or nil.
      attr_reader :size_percent #: Float?
      # Typeface name of the bullet, or nil.
      attr_reader :font_name #: String?

      # @param type [Symbol, String, nil] Kind: +:none+, +:character+, or +:auto_number+; an OOXML name
      #   becomes its Symbol.
      # @param character [String, nil] Character of a bullet of the kind +:character+.
      # @param auto_type [Symbol, String, nil] Numbering scheme of a bullet of the kind +:auto_number+, such
      #   as +:arabic_period+; an OOXML name becomes its Symbol.
      # @param start_at [Integer, nil] First number of a bullet of the kind +:auto_number+.
      # @param color [Elements::DrawingColor, Hash, String, nil] Color of the bullet.
      # @param size [Numeric, nil] Size in points; kept as a Float.
      # @param size_percent [Numeric, nil] Size in percent of the text; kept as a Float.
      # @param font_name [String, nil] Typeface name of the bullet.
      # @raise [ArgumentError] If a color is not a color.
      #: (?type: (Symbol | String)?, ?character: String?, ?auto_type: (Symbol | String)?, ?start_at: Integer?, ?color: untyped, ?size: Numeric?, ?size_percent: Numeric?, ?font_name: String?) -> void
      def initialize(type: nil, character: nil, auto_type: nil, start_at: nil, color: nil, size: nil, size_percent: nil, font_name: nil)
        @type = Enums.from_xml(:text_bullet_type, type)
        @character = character
        @auto_type = Enums.from_xml(:text_autonumber_scheme, auto_type)
        @start_at = start_at
        @color = DrawingColor.normalize(color)
        @size = MetadataRecord.float(size)
        @size_percent = MetadataRecord.float(size_percent)
        @font_name = font_name
        freeze
      end
    end

    # The properties of a paragraph of the text of a shape.
    #
    # @example
    #   paragraph = Elements::DrawingParagraph.new(alignment: :center, spacing: { before: 6 }, tab_stops: [{ position: 72 }])
    #   paragraph.alignment                #=> :center
    #   paragraph.spacing.before           #=> 6.0
    #   paragraph.tab_stops.first.position #=> 72.0
    #
    # @api public
    class DrawingParagraph
      include MetadataRecord

      value_attributes(
        :alignment, :font_alignment, :default_tab_size, :margin_left, :margin_right, :indent, :spacing, :rtl,
        :east_asian_line_break, :latin_line_break, :hanging_punctuation, :tab_stops, :bullet, :level, :default_font
      )

      # Horizontal alignment, such as +:left+, +:center+, or +:justify+, or nil.
      attr_reader :alignment #: (Symbol | String)?
      # Vertical alignment of characters of different sizes, such as +:baseline+, or nil.
      attr_reader :font_alignment #: (Symbol | String)?
      # Distance of the default tab stops in points, or nil.
      attr_reader :default_tab_size #: Float?
      # Left margin in points, or nil.
      attr_reader :margin_left #: Float?
      # Right margin in points, or nil.
      attr_reader :margin_right #: Float?
      # Indent of the first line in points; negative for a hanging indent, or nil.
      attr_reader :indent #: Float?
      # Spacing, or nil.
      attr_reader :spacing #: Elements::DrawingSpacing?
      # Tab stops, or nil for those of the style of the text. An empty list is a paragraph without tab stops.
      attr_reader :tab_stops #: Array[Elements::DrawingTabStop]?
      # Bullet, or nil.
      attr_reader :bullet #: Elements::DrawingBullet?
      # Level from 0 to 8, or nil.
      attr_reader :level #: Integer?
      # Font of the characters that give none, or nil.
      attr_reader :default_font #: Elements::DrawingFont?

      # @param alignment [Symbol, String, nil] Horizontal alignment, such as +:left+, +:center+, or
      #   +:justify+; an OOXML name becomes its Symbol.
      # @param font_alignment [Symbol, String, nil] Vertical alignment of characters of different sizes, such
      #   as +:baseline+; an OOXML name becomes its Symbol.
      # @param default_tab_size [Numeric, nil] Distance of the default tab stops in points; kept as a Float.
      # @param margin_left [Numeric, nil] Left margin in points; kept as a Float.
      # @param margin_right [Numeric, nil] Right margin in points; kept as a Float.
      # @param indent [Numeric, nil] Indent of the first line in points; negative for a hanging indent; kept
      #   as a Float.
      # @param spacing [Elements::DrawingSpacing, Hash, nil] Spacing.
      # @param rtl [Boolean, nil] Whether the text runs from right to left.
      # @param east_asian_line_break [Boolean, nil] Whether an East Asian word can be broken at the end of a
      #   line.
      # @param latin_line_break [Boolean, nil] Whether a Latin word can be broken at the end of a line without
      #   a hyphen.
      # @param hanging_punctuation [Boolean, nil] Whether punctuation at the end of a line stays on it in
      #   place of moving to the next one.
      # @param tab_stops [Array<Elements::DrawingTabStop, Hash>, nil] Tab stops.
      # @param bullet [Elements::DrawingBullet, Hash, nil] Bullet.
      # @param level [Integer, nil] Level from 0 to 8.
      # @param default_font [Elements::DrawingFont, Hash, nil] Font of the characters that give none.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?alignment: (Symbol | String)?, ?font_alignment: (Symbol | String)?, ?default_tab_size: Numeric?, ?margin_left: Numeric?, ?margin_right: Numeric?, ?indent: Numeric?, ?spacing: untyped, ?rtl: bool?, ?east_asian_line_break: bool?, ?latin_line_break: bool?, ?hanging_punctuation: bool?, ?tab_stops: Array[untyped]?, ?bullet: untyped, ?level: Integer?, ?default_font: untyped) -> void
      def initialize(alignment: nil, font_alignment: nil, default_tab_size: nil, margin_left: nil, margin_right: nil, indent: nil, spacing: nil, rtl: nil, east_asian_line_break: nil, latin_line_break: nil, hanging_punctuation: nil, tab_stops: nil, bullet: nil, level: nil, default_font: nil)
        @alignment = Enums.from_xml(:text_alignment, alignment)
        @font_alignment = Enums.from_xml(:text_font_alignment, font_alignment)
        @default_tab_size = MetadataRecord.float(default_tab_size)
        @margin_left = MetadataRecord.float(margin_left)
        @margin_right = MetadataRecord.float(margin_right)
        @indent = MetadataRecord.float(indent)
        @spacing = MetadataRecord.part(DrawingSpacing, :spacing, spacing)
        @rtl = rtl
        @east_asian_line_break = east_asian_line_break
        @latin_line_break = latin_line_break
        @hanging_punctuation = hanging_punctuation
        @tab_stops = MetadataRecord.parts(DrawingTabStop, :tab_stops, tab_stops)
        @bullet = MetadataRecord.part(DrawingBullet, :bullet, bullet)
        @level = level
        @default_font = MetadataRecord.part(DrawingFont, :default_font, default_font)
        freeze
      end

      # Returns whether the text runs from right to left.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def rtl?
        @rtl ? true : false
      end

      # Returns whether an East Asian word can be broken at the end of a line. true when nothing is given, as
      # in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def east_asian_line_break?
        @east_asian_line_break.nil? || @east_asian_line_break ? true : false
      end

      # Returns whether a Latin word can be broken at the end of a line without a hyphen. true when nothing is
      # given, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def latin_line_break?
        @latin_line_break.nil? || @latin_line_break ? true : false
      end

      # Returns whether punctuation at the end of a line stays on it in place of moving to the next one.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hanging_punctuation?
        @hanging_punctuation ? true : false
      end
    end

    # A run: a piece of the text of a shape that has one font.
    #
    # @example
    #   run = Elements::DrawingTextRun.new(text: "bold", font: { bold: true })
    #   run.text       #=> "bold"
    #   run.font.bold? #=> true
    #
    # @api public
    class DrawingTextRun
      include MetadataRecord

      value_attributes :text, :font

      # Text, or nil.
      attr_reader :text #: String?
      # Font, or nil.
      attr_reader :font #: Elements::DrawingFont?

      # @param text [String, nil] Text.
      # @param font [Elements::DrawingFont, Hash, nil] Font.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?text: String?, ?font: untyped) -> void
      def initialize(text: nil, font: nil)
        @text = text
        @font = MetadataRecord.part(DrawingFont, :font, font)
        freeze
      end
    end

    # A paragraph of the text of a shape: its text with one font, or its runs, and its properties.
    #
    # @example
    #   paragraph = Elements::DrawingTextParagraph.new(runs: [{ text: "plain " }, { text: "bold", font: { bold: true } }], paragraph_properties: { alignment: :center })
    #   paragraph.runs[1].font.bold?  #=> true
    #   paragraph.paragraph_properties.alignment #=> :center
    #
    # @api public
    class DrawingTextParagraph
      include MetadataRecord

      value_attributes :text, :runs, :font, :paragraph_properties, :end_paragraph_font, extra_keywords: %i[paragraph]
      value_lists :runs
      include ParagraphName

      # Text of a paragraph that has one font, or nil for one that has runs, or nil.
      attr_reader :text #: String?
      # Runs of a paragraph that has several.
      attr_reader :runs #: Array[Elements::DrawingTextRun]
      # Font of the text, or nil.
      attr_reader :font #: Elements::DrawingFont?
      # Properties of the paragraph, or nil.
      attr_reader :paragraph_properties #: Elements::DrawingParagraph?
      # Font of the end of the paragraph, or nil.
      attr_reader :end_paragraph_font #: Elements::DrawingFont?

      # @param text [String, nil] Text of a paragraph that has one font, or nil for one that has runs.
      # @param runs [Array<Elements::DrawingTextRun, Hash>, nil] Runs of a paragraph that has several.
      # @param font [Elements::DrawingFont, Hash, nil] Font of the text.
      # @param paragraph_properties [Elements::DrawingParagraph, Hash, nil] Properties of the paragraph.
      # @param end_paragraph_font [Elements::DrawingFont, Hash, nil] Font of the end of the paragraph.
      # @param paragraph [Elements::DrawingParagraph, Hash, nil] The name of +paragraph_properties+ before 0.5.1, which warns.
      # @raise [ArgumentError] If a part is neither its class, a Hash of its keywords, nor nil.
      #: (?text: String?, ?runs: Array[untyped]?, ?font: untyped, ?paragraph_properties: untyped, ?end_paragraph_font: untyped, ?paragraph: untyped) -> void
      def initialize(text: nil, runs: nil, font: nil, paragraph_properties: nil, end_paragraph_font: nil, paragraph: nil)
        paragraph_properties = DslHelpers.paragraph_properties({ paragraph: paragraph, paragraph_properties: paragraph_properties }, self.class.name)[:paragraph_properties] if paragraph
        @text = text
        @runs = MetadataRecord.list(DrawingTextRun, :runs, runs)
        @font = MetadataRecord.part(DrawingFont, :font, font)
        @paragraph_properties = MetadataRecord.part(DrawingParagraph, :paragraph_properties, paragraph_properties)
        @end_paragraph_font = MetadataRecord.part(DrawingFont, :end_paragraph_font, end_paragraph_font)
        freeze
      end
    end
  end
end
