# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  # Helper class for building cell styles with a fluent DSL.
  # Encapsulates font, fill, border, alignment, and number format properties.
  # @api public
  class StyleBuilder
    COLORS = {
      black: "FF000000",
      white: "FFFFFFFF",
      red: "FFFF0000",
      green: "FF00FF00",
      blue: "FF0000FF",
      yellow: "FFFFFF00",
      cyan: "FF00FFFF",
      magenta: "FFFF00FF",
      gray: "FF808080",
      grey: "FF808080"
    }.freeze

    CSS_COLORS = {
      aliceblue: "F0F8FF",
      antiquewhite: "FAEBD7",
      aqua: "00FFFF",
      aquamarine: "7FFFD4",
      azure: "F0FFFF",
      beige: "F5F5DC",
      bisque: "FFE4C4",
      black: "000000",
      blanchedalmond: "FFEBCD",
      blue: "0000FF",
      blueviolet: "8A2BE2",
      brown: "A52A2A",
      burlywood: "DEB887",
      cadetblue: "5F9EA0",
      chartreuse: "7FFF00",
      chocolate: "D2691E",
      coral: "FF7F50",
      cornflowerblue: "6495ED",
      cornsilk: "FFF8DC",
      crimson: "DC143C",
      cyan: "00FFFF",
      darkblue: "00008B",
      darkcyan: "008B8B",
      darkgoldenrod: "B8860B",
      darkgray: "A9A9A9",
      darkgrey: "A9A9A9",
      darkgreen: "006400",
      darkkhaki: "BDB76B",
      darkmagenta: "8B008B",
      darkolivegreen: "556B2F",
      darkorange: "FF8C00",
      darkorchid: "9932CC",
      darkred: "8B0000",
      darksalmon: "E9967A",
      darkseagreen: "8FBC8F",
      darkslateblue: "483D8B",
      darkslategray: "2F4F4F",
      darkslategrey: "2F4F4F",
      darkturquoise: "00CED1",
      darkviolet: "9400D3",
      deeppink: "FF1493",
      deepskyblue: "00BFFF",
      dimgray: "696969",
      dimgrey: "696969",
      dodgerblue: "1E90FF",
      firebrick: "B22222",
      floralwhite: "FFFAF0",
      forestgreen: "228B22",
      fuchsia: "FF00FF",
      gainsboro: "DCDCDC",
      ghostwhite: "F8F8FF",
      gold: "FFD700",
      goldenrod: "DAA520",
      gray: "808080",
      grey: "808080",
      green: "00FF00",
      greenyellow: "ADFF2F",
      honeydew: "F0FFF0",
      hotpink: "FF69B4",
      indianred: "CD5C5C",
      indigo: "4B0082",
      ivory: "FFFFF0",
      khaki: "F0E68C",
      lavender: "E6E6FA",
      lavenderblush: "FFF0F5",
      lawngreen: "7CFC00",
      lemonchiffon: "FFFACD",
      lightblue: "ADD8E6",
      lightcoral: "F08080",
      lightcyan: "E0FFFF",
      lightgoldenrodyellow: "FAFAD2",
      lightgray: "D3D3D3",
      lightgrey: "D3D3D3",
      lightgreen: "90EE90",
      lightpink: "FFB6C1",
      lightsalmon: "FFA07A",
      lightseagreen: "20B2AA",
      lightskyblue: "87CEFA",
      lightslategray: "778899",
      lightslategrey: "778899",
      lightsteelblue: "B0C4DE",
      lightyellow: "FFFFE0",
      lime: "00FF00",
      limegreen: "32CD32",
      linen: "FAF0E6",
      magenta: "FF00FF",
      maroon: "800000",
      mediumaquamarine: "66CDAA",
      mediumblue: "0000CD",
      mediumorchid: "BA55D3",
      mediumpurple: "9370DB",
      mediumseagreen: "3CB371",
      mediumslateblue: "7B68EE",
      mediumspringgreen: "00FA9A",
      mediumturquoise: "48D1CC",
      mediumvioletred: "C71585",
      midnightblue: "191970",
      mintcream: "F5FFFA",
      mistyrose: "FFE4E1",
      moccasin: "FFE4B5",
      navajowhite: "FFDEAD",
      navy: "000080",
      oldlace: "FDF5E6",
      olive: "808000",
      olivedrab: "6B8E23",
      orange: "FFA500",
      orangered: "FF4500",
      orchid: "DA70D6",
      palegoldenrod: "EEE8AA",
      palegreen: "98FB98",
      paleturquoise: "AFEEEE",
      palevioletred: "DB7093",
      papayawhip: "FFEFD5",
      peachpuff: "FFDAB9",
      peru: "CD853F",
      pink: "FFC0CB",
      plum: "DDA0DD",
      powderblue: "B0E0E6",
      purple: "800080",
      rebeccapurple: "663399",
      red: "FF0000",
      rosybrown: "BC8F8F",
      royalblue: "4169E1",
      saddlebrown: "8B4513",
      salmon: "FA8072",
      sandybrown: "F4A460",
      seagreen: "2E8B57",
      seashell: "FFF5EE",
      sienna: "A0522D",
      silver: "C0C0C0",
      skyblue: "87CEEB",
      slateblue: "6A5ACD",
      slategray: "708090",
      slategrey: "708090",
      snow: "FFFAFA",
      springgreen: "00FF7F",
      steelblue: "4682B4",
      tan: "D2B48C",
      teal: "008080",
      thistle: "D8BFD8",
      tomato: "FF6347",
      turquoise: "40E0D0",
      violet: "EE82EE",
      wheat: "F5DEB3",
      white: "FFFFFF",
      whitesmoke: "F5F5F5",
      yellow: "FFFF00",
      yellowgreen: "9ACD32"
    }.freeze

    BORDER_INDEX_MAP = {
      0 => :none,
      1 => :thin,
      2 => :medium,
      3 => :dashed,
      4 => :dotted,
      5 => :thick,
      6 => :double,
      7 => :hair,
      8 => :medium_dashed,
      9 => :dash_dot,
      10 => :medium_dash_dot,
      11 => :dash_dot_dot,
      12 => :medium_dash_dot_dot,
      13 => :slant_dash_dot
    }.freeze
    private_constant :COLORS, :CSS_COLORS, :BORDER_INDEX_MAP

    # Warns for the name of a color that 0.4.0 gives another color.
    #
    # @param name [Symbol]
    # @return [void]
    # @api private
    #: (Symbol name) -> void
    def self.warn_renamed_color(name)
      return unless name.equal?(:green)

      Deprecation.warn("The color :green is 00FF00, and will be 008000, as in CSS, in version 0.4.0. Use :lime for 00FF00, or \"008000\" for the green of CSS.", uplevel: nil)
    end

    # Returns the uppercase 8-digit ARGB hex string for a named color Symbol, or nil if unknown.
    #
    # @param name [Symbol]
    # @return [String, nil]
    # @api private
    #: (Symbol name) -> String?
    def self.named_color_rgb(name)
      warn_renamed_color(name)
      return COLORS[name] if COLORS.key?(name)

      hex = CSS_COLORS[name]
      hex ? "FF#{hex}" : nil
    end

    # Normalizes a color definition (CSS color name, hex code, or RGB integer) to an OpenXML hex color string.
    #
    # @example
    #   StyleBuilder.normalize_color(:navy)                 #=> "FF000080"
    #   StyleBuilder.normalize_color("#FF0000")             #=> "FFFF0000"
    #   StyleBuilder.normalize_color("#F00")                #=> "FFFF0000"
    #   StyleBuilder.normalize_color("FF0000", alpha: false) #=> "FF0000"
    #   StyleBuilder.normalize_color(0xFF0000)              #=> "FFFF0000"
    #
    # @param color [String, Symbol, Integer, nil]
    # @param alpha [Boolean] Whether to include the alpha channel ("AARRGGBB" vs "RRGGBB").
    # @return [String, nil]
    # @api private
    #: (String | Symbol | Integer | nil color, ?alpha: bool) -> String?
    def self.normalize_color(color, alpha: true)
      return nil if color.nil?

      hex = case color
            when Symbol, defined?(String) && String
              str = color.to_s.strip
              return nil if str.empty?

              # Strip leading colon (e.g. ":red")
              str = str.sub(/^:/, "")
              return nil if str.empty?

              sym_key = str.downcase.to_sym
              if CSS_COLORS.key?(sym_key)
                warn_renamed_color(sym_key)
                CSS_COLORS[sym_key]
              else
                # Hex string parsing
                clean_hex = str.sub(/^#/, "")
                case clean_hex.length
                when 3
                  if clean_hex.match?(/\A[0-9a-fA-F]{3}\z/)
                    r, g, b = clean_hex.chars
                    "#{r}#{r}#{g}#{g}#{b}#{b}".upcase
                  end
                when 6
                  clean_hex.upcase if clean_hex.match?(/\A[0-9a-fA-F]{6}\z/)
                when 8
                  if clean_hex.match?(/\A[0-9a-fA-F]{8}\z/)
                    return alpha ? clean_hex.upcase : clean_hex[2..7].upcase
                  end
                end
              end
            when Integer
              format("%06X", color & 0xFFFFFF)
            end

      return nil unless hex

      alpha ? "FF#{hex}" : hex
    end

    # Normalizes a border style symbol or integer index to a canonical OOXML border_style Symbol.
    #
    # @example
    #   StyleBuilder.normalize_border_style(1)                 #=> :thin
    #   StyleBuilder.normalize_border_style(:medium_dashed)    #=> :medium_dashed
    #   StyleBuilder.normalize_border_style(0)                 #=> :none
    #
    # @param style [Symbol, Integer, nil]
    # @return [Symbol, nil]
    # @api private
    #: (untyped style) -> Symbol?
    def self.normalize_border_style(style)
      return nil if style.nil?
      return BORDER_INDEX_MAP[style] if style.is_a?(Integer)

      style if style.is_a?(Symbol) && Elements::Enums.symbols_for(:border_style).include?(style)
    end

    # Normalizes a border style to a canonical Symbol, raising ArgumentError for an invalid style.
    #
    # @param style [Symbol, Integer]
    # @return [Symbol]
    # @api private
    #: (Symbol | Integer style) -> Symbol
    def self.border_style!(style)
      if style.is_a?(Integer)
        return BORDER_INDEX_MAP.fetch(style) do
          raise ArgumentError, "Invalid border_style index: #{style.inspect} (expected Integer in 0..13)"
        end
      end

      Elements::Enums.normalize_input!(:border_style, style, name: :border_style) ||
        raise(ArgumentError, "Invalid border_style: nil (expected a canonical Symbol)")
    end

    # Resolves a color symbol, string, or prefix to an aRGB hex string.
    #
    # @param color [Symbol, String, Object, nil]
    # @return [String, nil]
    # @api private
    #: (untyped color) -> String?
    def self.resolve_color(color)
      return nil unless color

      return Colors.palette_color(color, alpha: true) if color.is_a?(Integer) && defined?(Colors) && color >= 0 && color < Colors::INDEXED_COLORS.size

      if color.is_a?(Symbol) || (color.is_a?(String) && color.start_with?(":") && color.length > 1)
        key = color.to_s.sub(/^:/, "").to_sym
        warn_renamed_color(key)
        return COLORS[key] || (CSS_COLORS[key] ? "FF#{CSS_COLORS[key]}" : nil) || color.to_s
      end

      return normalize_color(color, alpha: true) || color.to_s if color.is_a?(String) && color.start_with?("#")

      color.to_s
    end

    # Creates a new style definition builder.
    #
    # @param name [String, nil] Optional style name.
    #: (?String? name) -> void
    def initialize(name = nil)
      @name = Elements.frozen_value(name)
      @font_props = {}
      @fill_props = {}
      @border_props = {}
      @num_fmt_id = nil
      @alignment = {}
      @protection = {}
    end

    # Style name, or nil when anonymous.
    attr_reader :name #: (String | Symbol)?

    # @api private
    attr_reader :font_props #: Hash[Symbol, untyped]

    # @api private
    attr_reader :fill_props #: Hash[Symbol, untyped]

    # @api private
    attr_reader :border_props #: Hash[Symbol, untyped]

    # The types of the options that take a plain value; see {Elements::AttributeTypes}.
    ATTRIBUTE_TYPES = {
      bold: :boolean, italic: :boolean, strike: :boolean, outline: :boolean, shadow: :boolean, condense: :boolean, extend: :boolean,
      superscript: :boolean, subscript: :boolean, font_name: :string, font_size: (1.0..409.0), family: (0..14), charset: (0..255),
      wrap_text: :boolean, shrink_to_fit: :boolean, indent: (0..250), text_rotation: [(-90..180), (255..255)].freeze,
      reading_order: Elements::AttributeTypes::UNSIGNED_INT, relative_indent: (-2_147_483_648..2_147_483_647),
      locked: :boolean, hidden: :boolean, border_outline: :boolean,
      number_format: [Elements::AttributeTypes::UNSIGNED_INT, :string].freeze
    }.freeze # :nodoc:

    # The values of the alignment options that version 0.4.0 accepts, where it accepts fewer than this version.
    NEXT_MINOR_ALIGNMENT_TYPES = { reading_order: (0..2), justify_last_line: :boolean }.freeze
    private_constant :NEXT_MINOR_ALIGNMENT_TYPES

    BORDER_SIDE_KEYS = %i[style color].freeze
    BORDER_DIAGONAL_KEYS = %i[style color up down].freeze
    private_constant :BORDER_SIDE_KEYS, :BORDER_DIAGONAL_KEYS

    # Top-level keys accepted by style(name, **opts).
    OPTION_KEYS = %i[
      font bold italic font_size font_name font_color underline strike outline shadow condense extend font_vertical_align superscript subscript
      fill fill_color fill_pattern fill_gradient
      border border_all border_left border_right border_top border_bottom border_start border_end border_vertical border_horizontal border_outline
      number_format
      alignment align_horizontal align_vertical wrap_text text_rotation indent shrink_to_fit
      protection locked hidden
    ].freeze

    # Keys accepted inside the nested option hashes.
    NESTED_OPTION_KEYS = {
      font: %i[bold italic size name color underline strike outline shadow condense extend vertical_align superscript subscript family charset scheme].freeze,
      fill: %i[pattern_type fg_color bg_color].freeze,
      fill_pattern: %i[pattern_type fg_color bg_color].freeze,
      border: %i[all left right top bottom diagonal start end vertical horizontal outline].freeze,
      alignment: %i[horizontal vertical wrap_text text_rotation indent shrink_to_fit reading_order justify_last_line relative_indent].freeze,
      protection: %i[locked hidden].freeze
    }.freeze

    # The groups of options that have a setter for a Hash.
    OPTION_GROUPS = %i[font fill border alignment protection].freeze
    private_constant :OPTION_GROUPS

    # Flat keys that the nested form of each group replaces; giving both is ambiguous.
    FLAT_KEYS_BY_GROUP = {
      font: %i[bold italic font_size font_name font_color underline strike outline shadow condense extend font_vertical_align superscript subscript].freeze,
      fill: %i[fill_color fill_pattern].freeze,
      border: %i[border_all border_left border_right border_top border_bottom border_start border_end border_vertical border_horizontal border_outline].freeze,
      alignment: %i[align_horizontal align_vertical wrap_text text_rotation indent shrink_to_fit].freeze,
      protection: %i[locked hidden].freeze
    }.freeze

    # Copies the option hashes, so a copy can change without affecting the original.
    #: (StyleBuilder source) -> void
    def initialize_copy(source)
      super
      @font_props = @font_props.dup
      @fill_props = @fill_props.dup
      @border_props = @border_props.dup
      @alignment = @alignment.dup
      @protection = @protection.dup
    end

    # Returns a copy of this style named +name+ that uses +number_format+.
    #
    # @param name [String] Name of the copy.
    # @param number_format [String, Integer] Number format of the copy.
    # @return [StyleBuilder]
    # @api private
    #: (String name, String | Integer number_format) -> StyleBuilder
    def with_number_format(name, number_format)
      copy = dup
      copy.instance_variable_set(:@name, name)
      copy.number_format = number_format
      copy
    end

    # Applies the options given to style(name, **opts).
    #
    # @api private
    #: (**untyped) -> self
    def apply_options_internal!(**opts)
      opts = fill_options_under_stored_names(opts)
      gradient = opts[:fill] if gradient?(opts[:fill])
      check_options!(gradient ? opts.merge(fill: {}) : opts)
      # A group that was read, such as an Elements::Font, goes through the setter, which takes it, and so does a gradient.
      held = opts.select { |group, value| OPTION_GROUPS.include?(group) && value && (!value.is_a?(Hash) || value.equal?(gradient)) }
      held.each { |group, value| public_send(:"#{group}=", value) }
      opts = opts.except(*held.keys)

      if opts.key?(:font)
        font(**opts[:font]) if opts[:font]
      else
        self.bold = opts[:bold] if opts.key?(:bold)
        self.italic = opts[:italic] if opts.key?(:italic)
        self.font_size = opts[:font_size] if opts.key?(:font_size)
        self.font_name = opts[:font_name] if opts.key?(:font_name)
        self.font_color = opts[:font_color] if opts.key?(:font_color)
        self.underline = opts[:underline] if opts.key?(:underline)
        self.strike = opts[:strike] if opts.key?(:strike)
        self.outline = opts[:outline] if opts.key?(:outline)
        self.shadow = opts[:shadow] if opts.key?(:shadow)
        self.condense = opts[:condense] if opts.key?(:condense)
        self.extend = opts[:extend] if opts.key?(:extend)
        self.font_vertical_align = opts[:font_vertical_align] if opts.key?(:font_vertical_align)
        DslHelpers.warn_two_scripts(opts)
        self.superscript = opts[:superscript] if opts.key?(:superscript)
        self.subscript = opts[:subscript] if opts.key?(:subscript)
      end

      if opts.key?(:fill)
        assign_fill_options(opts[:fill] || {})
      else
        self.fill_color = opts[:fill_color] if opts.key?(:fill_color)
        if opts.key?(:fill_pattern)
          pattern = opts[:fill_pattern]
          case pattern
          when nil, false
            nil
          when Symbol
            assign_fill_pattern(pattern, opts[:fill_color], nil)
          when Hash
            assign_fill_options(pattern)
          else
            raise ArgumentError, "fill_pattern must be a Symbol or Hash, got #{pattern.class}"
          end
        end
      end
      assign_gradient(DslHelpers.option_group!(:fill_gradient, opts[:fill_gradient])) if opts[:fill_gradient]

      if opts.key?(:border)
        border_opts = opts[:border] || {}
        self.border_all = border_opts[:all] if border_opts.key?(:all) && border_opts[:all]
        self.border_left = border_opts[:left] if border_opts.key?(:left) && border_opts[:left]
        self.border_right = border_opts[:right] if border_opts.key?(:right) && border_opts[:right]
        self.border_top = border_opts[:top] if border_opts.key?(:top) && border_opts[:top]
        self.border_bottom = border_opts[:bottom] if border_opts.key?(:bottom) && border_opts[:bottom]
        self.border_diagonal = border_opts[:diagonal] if border_opts.key?(:diagonal) && border_opts[:diagonal]
        self.border_start = border_opts[:start] if border_opts.key?(:start) && border_opts[:start]
        self.border_end = border_opts[:end] if border_opts.key?(:end) && border_opts[:end]
        self.border_vertical = border_opts[:vertical] if border_opts.key?(:vertical) && border_opts[:vertical]
        self.border_horizontal = border_opts[:horizontal] if border_opts.key?(:horizontal) && border_opts[:horizontal]
        self.border_outline = border_opts[:outline] if border_opts.key?(:outline) && !border_opts[:outline].nil?
      else
        self.border_all = opts[:border_all] if opts.key?(:border_all) && opts[:border_all]
        self.border_left = opts[:border_left] if opts.key?(:border_left) && opts[:border_left]
        self.border_right = opts[:border_right] if opts.key?(:border_right) && opts[:border_right]
        self.border_top = opts[:border_top] if opts.key?(:border_top) && opts[:border_top]
        self.border_bottom = opts[:border_bottom] if opts.key?(:border_bottom) && opts[:border_bottom]
        self.border_start = opts[:border_start] if opts.key?(:border_start) && opts[:border_start]
        self.border_end = opts[:border_end] if opts.key?(:border_end) && opts[:border_end]
        self.border_vertical = opts[:border_vertical] if opts.key?(:border_vertical) && opts[:border_vertical]
        self.border_horizontal = opts[:border_horizontal] if opts.key?(:border_horizontal) && opts[:border_horizontal]
        self.border_outline = opts[:border_outline] if opts.key?(:border_outline) && !opts[:border_outline].nil?
      end

      self.number_format = opts[:number_format] if opts.key?(:number_format)

      if opts.key?(:alignment)
        align_opts = opts[:alignment] || {}
        self.align_horizontal = align_opts[:horizontal] if align_opts.key?(:horizontal)
        self.align_vertical = align_opts[:vertical] if align_opts.key?(:vertical)
        self.wrap_text = align_opts[:wrap_text] if align_opts.key?(:wrap_text)
        self.text_rotation = align_opts[:text_rotation] if align_opts.key?(:text_rotation)
        self.indent = align_opts[:indent] if align_opts.key?(:indent)
        self.shrink_to_fit = align_opts[:shrink_to_fit] if align_opts.key?(:shrink_to_fit)
        # These three have no setter of their own; #alignment stores them the same way.
        %i[reading_order justify_last_line relative_indent].each do |name|
          @alignment[name] = alignment_value(name, align_opts[name]) unless align_opts[name].nil?
        end
      else
        self.align_horizontal = opts[:align_horizontal] if opts.key?(:align_horizontal)
        self.align_vertical = opts[:align_vertical] if opts.key?(:align_vertical)
        self.wrap_text = opts[:wrap_text] if opts.key?(:wrap_text)
        self.text_rotation = opts[:text_rotation] if opts.key?(:text_rotation)
        self.indent = opts[:indent] if opts.key?(:indent)
        self.shrink_to_fit = opts[:shrink_to_fit] if opts.key?(:shrink_to_fit)
      end

      if opts.key?(:protection)
        prot_opts = opts[:protection] || {}
        self.locked = prot_opts[:locked] if prot_opts.key?(:locked)
        self.hidden = prot_opts[:hidden] if prot_opts.key?(:hidden)
      else
        self.locked = opts[:locked] if opts.key?(:locked)
        self.hidden = opts[:hidden] if opts.key?(:hidden)
      end

      self
    end
    private :apply_options_internal!

    # Configures multiple font properties at once, or returns the font when called without arguments.
    # @param opts [Hash] The font properties. +family:+, +charset:+, and +scheme:+ (+:minor+ or +:major+) are those
    #   of a font that was read: Excel shows the font that the theme has for a scheme in place of the name.
    # @return [Elements::Font, void]
    # @api public
    #: () -> Elements::Font
    #: (**untyped) -> void
    def font(**opts)
      return Elements::Font.new(vertical_align: @font_props[:vert_align], **@font_props.except(:vert_align)) if opts.empty?

      opts = DslHelpers.validate_allowed_keywords(opts, allowed: NESTED_OPTION_KEYS[:font], context: "StyleBuilder#font")
      self.bold = opts[:bold] if opts.key?(:bold)
      self.italic = opts[:italic] if opts.key?(:italic)
      self.font_size = opts[:size] if opts.key?(:size)
      self.font_name = opts[:name] if opts.key?(:name)
      self.font_color = opts[:color] if opts.key?(:color)
      self.underline = opts[:underline] if opts.key?(:underline)
      self.strike = opts[:strike] if opts.key?(:strike)
      self.outline = opts[:outline] if opts.key?(:outline)
      self.shadow = opts[:shadow] if opts.key?(:shadow)
      self.condense = opts[:condense] if opts.key?(:condense)
      self.extend = opts[:extend] if opts.key?(:extend)
      self.font_vertical_align = opts[:vertical_align] if opts.key?(:vertical_align)
      DslHelpers.warn_two_scripts(opts)
      self.superscript = opts[:superscript] if opts.key?(:superscript)
      self.subscript = opts[:subscript] if opts.key?(:subscript)
      # The name takes these away, so they come after it.
      %i[family charset].each { |key| @font_props[key] = typed(key, opts[key]) if opts.key?(key) }
      @font_props[:scheme] = Elements::Enums.normalize_input!(:font_scheme, opts[:scheme], name: :scheme) if opts.key?(:scheme)
      nil
    end

    # Sets font options.
    # @param opts [Hash, Elements::Font, nil]
    # @return [Hash, Elements::Font, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::Font | bool)? opts) -> (Hash[Symbol, untyped] | Elements::Font | bool)?
    def font=(opts)
      font(**DslHelpers.option_group!(:font, opts).to_h)
      opts
    end

    # Sets the font to bold.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def bold=(value)
      @font_props[:bold] = typed(:bold, value) ? true : false
    end

    # Returns whether bold is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def bold?
      @font_props[:bold] ? true : false
    end

    # Sets the font to italic.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def italic=(value)
      @font_props[:italic] = typed(:italic, value) ? true : false
    end

    # Returns whether italic is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def italic?
      @font_props[:italic] ? true : false
    end

    # Sets the font outline decoration.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def outline=(value)
      @font_props[:outline] = typed(:outline, value) ? true : false
    end

    # Returns whether font outline is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def outline?
      @font_props[:outline] ? true : false
    end

    # Sets the font shadow decoration.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def shadow=(value)
      @font_props[:shadow] = typed(:shadow, value) ? true : false
    end

    # Returns whether font shadow is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def shadow?
      @font_props[:shadow] ? true : false
    end

    # Sets the font condense decoration.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def condense=(value)
      @font_props[:condense] = typed(:condense, value) ? true : false
    end

    # Returns whether font condense is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def condense?
      @font_props[:condense] ? true : false
    end

    # Sets the font extend decoration.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def extend=(value)
      @font_props[:extend] = typed(:extend, value) ? true : false
    end

    # Returns whether font extend is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def extend?
      @font_props[:extend] ? true : false
    end

    # Gets the font size in points.
    # @return [Integer, Float, nil]
    # @api public
    #: () -> (Integer | Float | nil)
    def font_size
      @font_props[:size]
    end

    # Sets the font size in points.
    # @param size_value [Integer, Float] The size in points (supports fractional sizes such as 10.5).
    # @return [Integer, Float]
    # @api public
    #: (Numeric size_value) -> Numeric
    def font_size=(size_value)
      typed(:font_size, size_value)
      val = size_value.is_a?(Float) && (size_value % 1).zero? ? size_value.to_i : size_value
      @font_props[:size] = val
      size_value
    end

    # Gets the font name.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def font_name
      Elements.frozen_value(@font_props[:name])
    end

    # Sets the font name.
    # @param name [String]
    # @return [String]
    # @api public
    #: (String? name) -> String?
    def font_name=(name)
      name = DslHelpers.own_value(typed(:font_name, name))
      # They tell of the name before, and Excel shows the font of a scheme in place of the name.
      %i[family charset scheme].each { |key| @font_props.delete(key) } if name != @font_props[:name]
      @font_props[:name] = name
    end

    # Gets the font color.
    # @return [Elements::Color, nil]
    # @api public
    #: () -> Elements::Color?
    def font_color
      @font_props[:color]
    end

    # Sets the font color.
    # @param color [Elements::Color, String, Symbol, Hash, nil]
    # @return [Elements::Color, nil]
    # @api public
    #: (untyped color) -> Elements::Color?
    def font_color=(color)
      @font_props[:color] = Elements::Color.normalize(color)
    end

    # Gets the font underline style.
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def underline
      @font_props[:underline]
    end

    # Sets the font underline style.
    # @param val [Symbol, Boolean, nil] Canonical Symbol (:single, :double, :single_accounting, :double_accounting, :none), boolean toggle, or nil.
    # @return [Symbol, Boolean, nil]
    # @api public
    #: (Symbol | bool | nil val) -> (Symbol | bool | nil)
    def underline=(val)
      mapped = if val.nil? || val == false
                 nil
               elsif val == true
                 :single
               else
                 Elements::Enums.normalize_input!(:underline, val, name: :underline)
               end
      @font_props[:underline] = mapped
      val
    end

    # Returns whether underline is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def underline?
      !@font_props[:underline].nil? && @font_props[:underline] != false
    end

    # Sets the font strikethrough.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def strike=(value)
      @font_props[:strike] = typed(:strike, value) ? true : false
    end

    # Returns whether strikethrough is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def strike?
      @font_props[:strike] ? true : false
    end

    # Gets the vertical alignment of the font.
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def font_vertical_align
      @font_props[:vert_align]
    end

    # Sets the vertical alignment of the font.
    # @param val [Symbol, nil] Vertical alignment (:superscript, :subscript, :baseline, or nil).
    # @return [Symbol, nil]
    # @raise [ArgumentError] If +val+ is not a recognized canonical vertical alignment Symbol.
    # @api public
    #: (Symbol? val) -> Symbol?
    def font_vertical_align=(val)
      if val.nil?
        @font_props.delete(:vert_align)
      else
        @font_props[:vert_align] = Elements::Enums.normalize_input!(:vertical_align_run, val, name: :font_vertical_align)
      end
      val
    end

    # Sets the font to superscript.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def superscript=(val)
      typed(:superscript, val)
      if val
        @font_props[:vert_align] = :superscript
      elsif @font_props[:vert_align] == :superscript
        @font_props.delete(:vert_align)
      end
      val
    end

    # Returns whether superscript is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def superscript?
      @font_props[:vert_align] == :superscript
    end

    # Sets the font to subscript.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def subscript=(val)
      typed(:subscript, val)
      if val
        @font_props[:vert_align] = :subscript
      elsif @font_props[:vert_align] == :subscript
        @font_props.delete(:vert_align)
      end
      val
    end

    # Returns whether subscript is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def subscript?
      @font_props[:vert_align] == :subscript
    end

    # --- Fill Properties ---

    # Sets or gets the fill pattern.
    # @param pattern_type [Symbol, nil] The pattern type.
    # @param foreground_color [Elements::Color, String, Symbol, Hash, nil] The foreground color.
    # @param background_color [Elements::Color, String, Symbol, Hash, nil] The background color.
    # @param fg_color [Elements::Color, String, Symbol, Hash, nil] The foreground color. Deprecated:
    #   warns, and is rejected in version 0.4.0; use +foreground_color:+.
    # @param bg_color [Elements::Color, String, Symbol, Hash, nil] The background color. Deprecated:
    #   warns, and is rejected in version 0.4.0; use +background_color:+.
    # @return [Symbol, void, nil]
    # @raise [ArgumentError] If a color is given under both of its names.
    # @api public
    #: () -> Symbol?
    #: (?Symbol? pattern_type, ?foreground_color: untyped, ?background_color: untyped, ?fg_color: untyped, ?bg_color: untyped) -> void
    def fill_pattern(pattern_type = nil, foreground_color: nil, background_color: nil, fg_color: nil, bg_color: nil)
      colors = { foreground_color: foreground_color, background_color: background_color, fg_color: fg_color, bg_color: bg_color }.compact
      colors = DslHelpers.rename_keywords(colors, DslHelpers::FILL_KEYWORDS, "StyleBuilder#fill_pattern")
      return @fill_props[:pattern_type] if pattern_type.nil? && colors.empty?

      assign_fill_pattern(pattern_type, colors[:fg_color], colors[:bg_color])
    end

    # Sets the fill pattern.
    # @param pattern [Symbol, Hash, nil]
    # @return [Object]
    # @api public
    #: (untyped pattern) -> untyped
    def fill_pattern=(pattern)
      if pattern.is_a?(Hash)
        validated = DslHelpers.validate_allowed_keywords(
          pattern,
          allowed: NESTED_OPTION_KEYS[:fill_pattern],
          context: "StyleBuilder#fill_pattern=",
          aliases: { pattern: :pattern_type },
          changes: DslHelpers::FILL_KEYWORDS
        )
        assign_fill_pattern(validated[:pattern_type] || :solid, validated[:fg_color], validated[:bg_color])
      else
        @fill_props.delete(:gradient)
        @fill_props[:pattern_type] = Elements::Enums.normalize_input!(:pattern_type, pattern, name: :pattern_type)
      end
      pattern
    end

    # Gets a solid fill color.
    # @return [Elements::Color, nil]
    # @api public
    #: () -> Elements::Color?
    def fill_color
      @fill_props[:fg_color]
    end

    # Sets a solid fill color.
    # @param color [Elements::Color, String, Symbol, Hash, nil]
    # @return [Elements::Color, nil]
    # @api public
    #: (untyped color) -> Elements::Color?
    def fill_color=(color)
      @fill_props.delete(:gradient)
      @fill_props.delete(:bg_color)
      @fill_props[:pattern_type] = :solid
      @fill_props[:fg_color] = Elements::Color.normalize(color)
    end

    # Configures fill properties, or returns the fill when called without arguments.
    # @param pattern_type [Symbol, nil]
    # @param foreground_color [Elements::Color, String, Symbol, Hash, nil]
    # @param background_color [Elements::Color, String, Symbol, Hash, nil]
    # @param fg_color [Elements::Color, String, Symbol, Hash, nil] Deprecated: warns, and is rejected
    #   in version 0.4.0; use +foreground_color:+.
    # @param bg_color [Elements::Color, String, Symbol, Hash, nil] Deprecated: warns, and is rejected
    #   in version 0.4.0; use +background_color:+.
    # @param gradient [Hash, Elements::GradientFill, nil] A gradient in place of a pattern, with the keys that {#fill_gradient} takes.
    # @return [Elements::Fill, void]
    # @raise [ArgumentError] If a color is given under both of its names, or a pattern beside a gradient.
    # @api public
    #: () -> Elements::Fill
    #: (?pattern_type: Symbol?, ?foreground_color: untyped, ?background_color: untyped, ?fg_color: untyped, ?bg_color: untyped, ?gradient: untyped) -> void
    def fill(pattern_type: nil, foreground_color: nil, background_color: nil, fg_color: nil, bg_color: nil, gradient: nil)
      colors = { foreground_color: foreground_color, background_color: background_color, fg_color: fg_color, bg_color: bg_color }.compact
      if gradient
        gradient?({ gradient: gradient, pattern_type: pattern_type, **colors })
        return assign_gradient(gradient)
      end
      colors = DslHelpers.rename_keywords(colors, DslHelpers::FILL_KEYWORDS, "StyleBuilder#fill")
      return Elements::Fill.new(**@fill_props) if pattern_type.nil? && colors.empty?

      assign_fill_pattern(pattern_type || :solid, colors[:fg_color], colors[:bg_color])
    end

    # Sets fill options.
    #
    # Takes what {#fill} returns, and the Hash of it, as well: a pattern fill, or a gradient fill
    # under +gradient:+.
    #
    # @param opts [Hash, Elements::Fill, Symbol] Fill options, a fill, or a pattern type.
    # @return [Object]
    # @api public
    #: (untyped opts) -> untyped
    def fill=(opts)
      # A fill holds its colors under the names the 0.3 series stores, which a Hash warns for.
      props = opts.is_a?(Elements::Fill) ? opts.to_h : opts
      changes = (DslHelpers::FILL_KEYWORDS unless opts.is_a?(Elements::Fill))
      if gradient?(props)
        assign_gradient(props.fetch(:gradient))
      elsif props.is_a?(Hash)
        validated = DslHelpers.validate_allowed_keywords(
          props,
          allowed: NESTED_OPTION_KEYS[:fill],
          context: "StyleBuilder#fill=",
          aliases: { pattern: :pattern_type, color: :foreground_color },
          changes: changes
        )
        assign_fill_options(validated)
      else
        DslHelpers.option_group!(:fill, props || nil) unless props.is_a?(Symbol)
        assign_fill_pattern(props, nil, nil) unless props.nil?
      end
      opts
    end

    # Sets a gradient fill, or returns the fill when called without arguments.
    #
    # The returned {Elements::Fill} holds the gradient in {Elements::Fill#gradient}.
    # It is nil when the fill is not a gradient.
    #
    # @param type [String, nil] The gradient type.
    # @param degree [Numeric, nil] The direction of a linear gradient in degrees. The gradient of a shape has it as +angle+.
    # @param stops [Array<Hash>, nil] The gradient stops, each +{ position:, color: }+ with a position from 0 to 1. Those of
    #   a shape are from 0 to 100.
    # @param left [Numeric, nil] The left edge of the inner rectangle of a gradient of the type +:path+, from 0 to 1.
    # @param right [Numeric, nil] Its right edge.
    # @param top [Numeric, nil] Its top edge.
    # @param bottom [Numeric, nil] Its bottom edge.
    # @return [Elements::Fill, void, nil]
    # @raise [ArgumentError] If a stop is not such a Hash, has another key, or has a color that is not a color.
    # @api public
    #: () -> Elements::Fill?
    #: (?type: Symbol?, ?degree: Numeric | nil, ?stops: Array[untyped]?, ?left: Numeric?, ?right: Numeric?, ?top: Numeric?, ?bottom: Numeric?) -> void
    def fill_gradient(type: nil, degree: nil, stops: [], left: nil, right: nil, top: nil, bottom: nil)
      return (fill if @fill_props[:gradient]) if [type, degree, left, right, top, bottom].none? && (stops.nil? || stops.empty?)

      type = Elements::Enums.normalize_input!(:gradient_type, type, name: :type)
      normalized_stops = stops&.map do |stop|
        stop.is_a?(Hash) && stop.key?(:color) ? stop.merge(color: Elements::Color.normalize(stop[:color])) : stop
      end
      gradient = {
        type: type,
        degree: degree,
        left: left, right: right, top: top, bottom: bottom,
        stops: normalized_stops
      }.compact
      # Raises here for stops that Elements::GradientFill does not take, when built and when streamed.
      Elements::GradientFill.new(**gradient)
      @fill_props.clear
      @fill_props[:gradient] = gradient
      nil
    end

    # --- Border Properties ---

    # Configures multiple border properties, or returns the border when called without arguments.
    #
    # @param all [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for all sides.
    # @param left [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for left border.
    # @param right [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for right border.
    # @param top [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for top border.
    # @param bottom [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for bottom border.
    # @param diagonal [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for diagonal border.
    # @param start [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for logical start border (`<start>`).
    # @param end [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for logical end border (`<end>`).
    # @param vertical [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for inner vertical border (`<vertical>`).
    # @param horizontal [Symbol, Integer, Hash, Elements::BorderSide, nil] Style or options for inner horizontal border (`<horizontal>`).
    # @param outline [Boolean, nil] Whether border applies to the outer outline (`outline` attribute).
    # @return [Elements::Border, void]
    # @api public
    #: () -> Elements::Border
    #: (?all: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?left: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?right: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?top: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?bottom: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?diagonal: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?start: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?end: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?vertical: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?horizontal: (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide)?, ?outline: bool?) -> void
    def border(all: nil, left: nil, right: nil, top: nil, bottom: nil, diagonal: nil, start: nil, end: nil, vertical: nil, horizontal: nil, outline: nil)
      end_side = binding.local_variable_get(:end)
      if all.nil? && left.nil? && right.nil? && top.nil? && bottom.nil? && diagonal.nil? &&
         start.nil? && end_side.nil? && vertical.nil? && horizontal.nil? && outline.nil?
        return Elements::Border.new(**@border_props)
      end

      self.border_all = all if all
      self.border_left = left if left
      self.border_right = right if right
      self.border_top = top if top
      self.border_bottom = bottom if bottom
      self.border_diagonal = diagonal if diagonal
      self.border_start = start if start
      self.border_end = end_side if end_side
      self.border_vertical = vertical if vertical
      self.border_horizontal = horizontal if horizontal
      self.border_outline = outline unless outline.nil?
      nil
    end

    # Sets border options.
    #
    # Takes what {#border} returns, and the Hash of it, as well. They hold the directions of the
    # diagonal line as +diagonal_up:+ and +diagonal_down:+ beside +diagonal:+.
    #
    # @param opts [Hash, Elements::Border, nil]
    # @return [Hash, Elements::Border, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::Border | bool)? opts) -> (Hash[Symbol, untyped] | Elements::Border | bool)?
    def border=(opts)
      props = DslHelpers.option_group!(:border, opts).to_h
      directions = { up: props[:diagonal_up], down: props[:diagonal_down] }.compact
      props = props.except(:diagonal_up, :diagonal_down)
      diagonal = props[:diagonal]
      diagonal = diagonal.to_h if diagonal.is_a?(Elements::BorderSide)
      props[:diagonal] = diagonal.merge(directions) if diagonal.is_a?(Hash)
      border(**props)
      opts
    end

    # Sets all outer borders (left, right, top, bottom) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_all=(value)
      if [nil, false].include?(value)
        %i[left right top bottom].each { |side| @border_props.delete(side) }
      else
        entry, = normalize_border_entry(value, context: "StyleBuilder#border_all=")
        @border_props[:left] = entry.dup
        @border_props[:right] = entry.dup
        @border_props[:top] = entry.dup
        @border_props[:bottom] = entry.dup
      end
      value
    end

    # Sets the left border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_left=(value)
      assign_border_side(:left, value)
    end

    # Returns the left border, or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_left
      border_side(:left)
    end

    # Sets the right border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_right=(value)
      assign_border_side(:right, value)
    end

    # Returns the right border, or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_right
      border_side(:right)
    end

    # Sets the top border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_top=(value)
      assign_border_side(:top, value)
    end

    # Returns the top border, or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_top
      border_side(:top)
    end

    # Sets the bottom border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_bottom=(value)
      assign_border_side(:bottom, value)
    end

    # Returns the bottom border, or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_bottom
      border_side(:bottom)
    end

    # Sets the diagonal border from a style value, option hash (+{ style:, color:, up:, down: }+), or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, option hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_diagonal=(value)
      if [nil, false].include?(value)
        @border_props.delete(:diagonal)
        @border_props.delete(:diagonal_up)
        @border_props.delete(:diagonal_down)
      else
        entry, opts = normalize_border_entry(value, context: "StyleBuilder#border_diagonal=", diagonal: true)
        @border_props[:diagonal] = entry
        # A border side, as #border_diagonal returns it, holds no directions: the ones that are set stay.
        assign_diagonal_directions(opts) unless value.is_a?(Elements::BorderSide)
      end
      value
    end

    # Returns the diagonal border line, or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_diagonal
      border_side(:diagonal)
    end

    # Sets the logical start border (`<start>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_start=(value)
      assign_border_side(:start, value)
    end

    # Returns the logical start border (`<start>`), or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_start
      border_side(:start)
    end

    # Sets the logical end border (`<end>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_end=(value)
      assign_border_side(:end, value)
    end

    # Returns the logical end border (`<end>`), or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_end
      border_side(:end)
    end

    # Sets the inner vertical border (`<vertical>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_vertical=(value)
      assign_border_side(:vertical, value)
    end

    # Returns the inner vertical border (`<vertical>`), or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_vertical
      border_side(:vertical)
    end

    # Sets the inner horizontal border (`<horizontal>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, Elements::BorderSide, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, Elements::BorderSide, nil]
    # @api public
    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def border_horizontal=(value)
      assign_border_side(:horizontal, value)
    end

    # Returns the inner horizontal border (`<horizontal>`), or nil when it is not set.
    # @return [Elements::BorderSide, nil]
    # @api public
    #: () -> Elements::BorderSide?
    def border_horizontal
      border_side(:horizontal)
    end

    # Returns whether border applies to the outer outline (`outline` attribute on `<border>`).
    # @return [Boolean]
    # @api public
    #: () -> bool
    def border_outline?
      @border_props[:outline] ? true : false
    end

    # Sets whether border applies to the outer outline (`outline` attribute on `<border>`).
    # @param value [Boolean] Whether outline border behavior is enabled.
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def border_outline=(value)
      @border_props[:outline] = typed(:border_outline, value) ? true : false
    end

    # --- Alignment Properties ---

    # Configures or returns alignment properties.
    # When called with 0 arguments/keywords, returns the alignment as an {Elements::Alignment}.
    # When called with keyword arguments, merges the properties and returns nil.
    #
    # @param horizontal [String, Symbol, nil] Horizontal alignment (:left, :center, :right, :fill, :justify, etc.).
    # @param vertical [String, Symbol, nil] Vertical alignment (:top, :center, :bottom, :justify, :distributed).
    # @param wrap_text [Boolean, nil] Whether to wrap text within the cell.
    # @param text_rotation [Integer, nil] Text rotation in degrees (-90 to 90; see {#text_rotation=}), or 255 for stacked letters.
    # @param indent [Integer, nil] Indentation level (0-250).
    # @param shrink_to_fit [Boolean, nil] Whether to shrink text to fit cell width.
    # @param reading_order [Integer, nil] Reading order (0: context, 1: left-to-right, 2: right-to-left).
    # @param justify_last_line [Boolean, nil] Whether to justify the last line of text.
    # @param relative_indent [Integer, nil] Relative indentation level.
    # @return [Elements::Alignment, void]
    # @api public
    #: () -> Elements::Alignment
    #: (?horizontal: Symbol?, ?vertical: Symbol?, ?wrap_text: bool?, ?text_rotation: Integer?, ?indent: Integer?, ?shrink_to_fit: bool?, ?reading_order: Integer?, ?justify_last_line: bool?, ?relative_indent: Integer?) -> void
    def alignment(horizontal: nil, vertical: nil, wrap_text: nil, text_rotation: nil, indent: nil, shrink_to_fit: nil, reading_order: nil, justify_last_line: nil, relative_indent: nil)
      return Elements::Alignment.new(**@alignment) if horizontal.nil? && vertical.nil? && wrap_text.nil? && text_rotation.nil? && indent.nil? && shrink_to_fit.nil? && reading_order.nil? && justify_last_line.nil? && relative_indent.nil?

      self.align_horizontal = horizontal unless horizontal.nil?
      self.align_vertical = vertical unless vertical.nil?
      self.wrap_text = wrap_text unless wrap_text.nil?
      self.text_rotation = text_rotation unless text_rotation.nil?
      self.indent = indent unless indent.nil?
      self.shrink_to_fit = shrink_to_fit unless shrink_to_fit.nil?
      @alignment[:reading_order] = alignment_value(:reading_order, reading_order) unless reading_order.nil?
      @alignment[:justify_last_line] = alignment_value(:justify_last_line, justify_last_line) unless justify_last_line.nil?
      @alignment[:relative_indent] = alignment_value(:relative_indent, relative_indent) unless relative_indent.nil?
      nil
    end

    # Sets alignment options.
    #
    # @param opts [Hash, Elements::Alignment, nil]
    # @return [Hash, Elements::Alignment, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::Alignment | bool)? opts) -> (Hash[Symbol, untyped] | Elements::Alignment | bool)?
    def alignment=(opts)
      alignment(**DslHelpers.option_group!(:alignment, opts).to_h)
      opts
    end

    # Gets horizontal alignment.
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def align_horizontal
      @alignment[:horizontal]
    end

    # Sets horizontal alignment.
    # @param value [Symbol, nil]
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? value) -> Symbol?
    def align_horizontal=(value)
      @alignment[:horizontal] = Elements::Enums.normalize_input!(:horizontal_alignment, value, name: :horizontal)
    end

    # Gets vertical alignment.
    # @return [Symbol, nil]
    # @api public
    #: () -> Symbol?
    def align_vertical
      @alignment[:vertical]
    end

    # Sets vertical alignment.
    # @param value [Symbol, nil]
    # @return [Symbol, nil]
    # @api public
    #: (Symbol? value) -> Symbol?
    def align_vertical=(value)
      @alignment[:vertical] = Elements::Enums.normalize_input!(:vertical_alignment, value, name: :vertical)
    end

    # Sets text wrapping.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def wrap_text=(value)
      @alignment[:wrap_text] = typed(:wrap_text, value) ? true : false
    end

    # Returns whether text wrapping is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def wrap_text?
      @alignment[:wrap_text] ? true : false
    end

    # Sets shrink to fit.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def shrink_to_fit=(value)
      @alignment[:shrink_to_fit] = typed(:shrink_to_fit, value) ? true : false
    end

    # Returns whether shrink to fit is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def shrink_to_fit?
      @alignment[:shrink_to_fit] ? true : false
    end

    # Gets text rotation as the file holds it: 91 to 180 stand for -1 to -90 degrees.
    # Version 0.4.0 returns -90 to -1 for them.
    # @return [Numeric, nil]
    # @api public
    #: () -> (Numeric | nil)
    def text_rotation
      @alignment[:text_rotation]
    end

    # Sets text rotation in degrees, as Excel shows it: 1 to 90 turns the text up, and -90 to -1
    # turns it down. The values of the file are taken as well: 91 to 180 for -1 to -90, and 255 for
    # letters that are stacked.
    # @param value [Integer, nil]
    # @return [Integer, nil]
    # @api public
    #: (Numeric? value) -> Numeric?
    def text_rotation=(value)
      degrees = typed(:text_rotation, value)
      @alignment[:text_rotation] = degrees&.negative? ? 90 - degrees : degrees
    end

    # Gets text indent.
    # @return [Integer, nil]
    # @api public
    #: () -> (Integer | nil)
    def indent
      @alignment[:indent]
    end

    # Sets text indent.
    # @param value [Numeric]
    # @return [Numeric]
    # @api public
    #: (Numeric value) -> Numeric
    def indent=(value)
      @alignment[:indent] = typed(:indent, value)
    end

    # --- Protection Properties ---

    # Configures or returns cell protection properties.
    # When called with 0 arguments/keywords, returns the protection as an {Elements::CellProtection}.
    # When called with keyword arguments, merges the properties and returns nil.
    #
    # @param locked [Boolean, nil]
    # @param hidden [Boolean, nil]
    # @return [Elements::CellProtection, void]
    # @api public
    #: () -> Elements::CellProtection
    #: (?locked: bool?, ?hidden: bool?) -> void
    def protection(locked: nil, hidden: nil)
      return Elements::CellProtection.new(**@protection) if locked.nil? && hidden.nil?

      self.locked = locked unless locked.nil?
      self.hidden = hidden unless hidden.nil?
      nil
    end

    # Sets protection options.
    #
    # @param opts [Hash, Elements::CellProtection, nil]
    # @return [Hash, Elements::CellProtection, nil]
    # @api public
    #: ((Hash[Symbol, untyped] | Elements::CellProtection | bool)? opts) -> (Hash[Symbol, untyped] | Elements::CellProtection | bool)?
    def protection=(opts)
      protection(**DslHelpers.option_group!(:protection, opts).to_h)
      opts
    end

    # Sets whether the cell is locked.
    #
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def locked=(value)
      @protection[:locked] = typed(:locked, value) ? true : false
    end

    # Returns whether the cell is locked.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def locked?
      @protection[:locked] != false
    end

    # Sets whether the cell formula is hidden.
    #
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def hidden=(value)
      @protection[:hidden] = typed(:hidden, value) ? true : false
    end

    # Returns whether the cell formula is hidden.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def hidden?
      @protection[:hidden] ? true : false
    end

    # --- Number Format ---

    # Gets the number format.
    # @return [String, Integer, nil]
    # @api public
    #: () -> (String | Integer | nil)
    def number_format
      Elements.frozen_value(@num_fmt_id)
    end

    # Sets the number format.
    # @param num_fmt_id [String, Integer]
    # @return [String, Integer]
    # @api public
    #: (String | Integer num_fmt_id) -> (String | Integer)
    def number_format=(num_fmt_id)
      DslHelpers.warn_unwritten_value("number_format #{num_fmt_id} is not the number of a built-in format, and Excel shows the General format for it") if num_fmt_id.is_a?(Integer) && !Ooxml::Utils::BUILTIN_NUM_FMT_CODES.key?(num_fmt_id) && !num_fmt_id.between?(27, 81)
      @num_fmt_id = DslHelpers.own_value(typed(:number_format, num_fmt_id))
    end

    # Register this style with the given Writer, returning the style_id.
    # writer:: Xlsxrb::Ooxml::Writer instance
    # @api private
    #: (untyped writer, ?xf_id: Integer) -> Integer
    def register_with(writer, xf_id: 0)
      cell_style_opts = register_components(writer)
      cell_style_opts[:xf_id] = xf_id
      writer.add_cell_style(**cell_style_opts)
    end

    # Registers a named cell style (<cellStyle> / <cellStyleXfs>) and its linked cellXf
    # entry with the given Writer, returning [xf_id, style_id].
    #
    # @api private
    #: (StyleBuilder style_builder, untyped writer, name: String, ?builtin_id: Integer?, ?i_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?) -> [Integer, Integer]
    def self.register_named_cell_style(style_builder, writer, name:, builtin_id: nil, i_level: nil, hidden: nil, custom_builtin: nil)
      style_builder.send(:register_named_cell_style_with, writer, name: name, builtin_id: builtin_id, i_level: i_level,
                                                                  hidden: hidden, custom_builtin: custom_builtin)
    end

    # Returns whether +other+ describes the same cell format, whatever the names.
    #
    # @param other [StyleBuilder]
    # @return [Boolean]
    # @api private
    #: (StyleBuilder other) -> bool
    def same_format?(other)
      format_signature == other.format_signature
    end

    protected

    # Returns the internal array of style property hashes and number format used to compare formats.
    #
    # @return [Array<Object>]
    # @api private
    #: () -> Array[untyped]
    def format_signature
      [@font_props, @fill_props, @border_props, @num_fmt_id, @alignment, @protection]
    end

    private

    # Sets the pattern of the fill and the colors that are given, in place of a gradient.
    #: (untyped pattern_type, untyped fg_color, untyped bg_color) -> nil
    def assign_fill_pattern(pattern_type, fg_color, bg_color)
      @fill_props.delete(:gradient)
      @fill_props[:pattern_type] = Elements::Enums.normalize_input!(:pattern_type, pattern_type, name: :pattern_type) if pattern_type
      @fill_props[:fg_color] = Elements::Color.normalize(fg_color) if fg_color
      @fill_props[:bg_color] = Elements::Color.normalize(bg_color) if bg_color
      if bg_color && @fill_props[:pattern_type].equal?(:solid) && !@fill_props[:fg_color]
        DslHelpers.warn_unwritten_value("The background_color: of a solid fill is the color behind the pattern, which Excel does not show; " \
                                        "give foreground_color: or fill_color: for the color of the cell")
      end
      nil
    end

    # Sets the pattern and the colors that a Hash of fill options gives, which is a solid fill for
    # colors alone. A Hash without any of them sets nothing.
    #: (Hash[Symbol, untyped] options) -> nil
    def assign_fill_options(options)
      pattern, fg_color, bg_color = options.values_at(:pattern_type, :fg_color, :bg_color)
      assign_fill_pattern(pattern || :solid, fg_color, bg_color) unless pattern.nil? && fg_color.nil? && bg_color.nil?
    end

    # Returns +opts+ with the colors of fill: and fill_pattern: under the names the 0.3 series
    # stores, and warns for a color given under the name that 0.4.0 rejects.
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def fill_options_under_stored_names(opts)
      %i[fill fill_pattern].each_with_object(opts.dup) do |group, stored|
        stored[group] = DslHelpers.rename_keywords(opts[group], DslHelpers::FILL_KEYWORDS, "style #{group}") if opts[group].is_a?(Hash)
      end
    end

    # Returns +value+ after checking it against the type declared for the option +name+.
    #: (Symbol name, untyped value) -> untyped
    def typed(name, value)
      Elements::AttributeTypes.check!(StyleBuilder, { name => value })
      value
    end

    # Checks reading_order, justify_last_line, or relative_indent, which have no setter of their own.
    # A value that would be written as an attribute the schema rejects raises ArgumentError. A value
    # outside the documented ones that is written as a valid attribute is kept and warns, because
    # version 0.3.0 accepted it; version 0.4.0 rejects it.
    #: (Symbol name, untyped value) -> untyped
    def alignment_value(name, value)
      typed(name, value)
      expected = NEXT_MINOR_ALIGNMENT_TYPES[name]
      return value if expected.nil? || Elements::AttributeTypes.match?(expected, value)

      Deprecation.warn("#{name}: #{value.inspect} for alignment is deprecated; use #{Elements::AttributeTypes.describe(expected)}. " \
                       "It will be rejected in version 0.4.0.", uplevel: nil)
      value
    end

    # Sets the gradient that is given as a Hash or as an Elements::GradientFill, and none for nil.
    #: (untyped gradient) -> void
    def assign_gradient(gradient)
      gradient = Elements::Fill.new(gradient: gradient).gradient unless gradient.is_a?(Hash)
      fill_gradient(**gradient.to_h)
    end

    # Whether +fill+ is the Hash of a fill with a gradient, which has no pattern beside it.
    #: (untyped fill) -> bool
    def gradient?(fill)
      return false unless fill.is_a?(Hash) && fill.key?(:gradient)
      raise ArgumentError, "Give a fill either gradient: or a pattern, not both" if fill[:gradient] && fill.compact.size > 1

      fill.size == 1
    end

    # Raises ArgumentError for option keys style(name, **opts) does not know, and for a nested
    # group (font:, fill:, ...) given together with its flat keys, which would be ignored.
    #: (Hash[Symbol, untyped] opts) -> void
    def check_options!(opts)
      opts.each_key { |key| raise ArgumentError, unknown_option_message(key, OPTION_KEYS, "style option") unless OPTION_KEYS.include?(key) }

      NESTED_OPTION_KEYS.each do |group, allowed|
        nested = opts[group]
        DslHelpers.option_group!(group, nested || nil) unless group == :fill_pattern
        next unless nested.is_a?(Hash)

        nested.each_key { |key| raise ArgumentError, unknown_option_message(key, current_option_keys(group, allowed), "#{group}: option") unless allowed.include?(key) }
      end

      FLAT_KEYS_BY_GROUP.each do |group, flat_keys|
        next unless opts.key?(group)

        mixed = flat_keys.select { |key| opts.key?(key) }
        next if mixed.empty?

        raise ArgumentError, "Give #{group} options either as #{group}: { ... } or as flat keys, not both (got #{group}: and #{mixed.map(&:inspect).join(", ")})"
      end
    end

    # Returns the keys to name in a message about the nested options of +group+: the colors of a
    # fill under the names that 0.4.0 keeps.
    #: (Symbol group, Array[Symbol] allowed) -> Array[Symbol]
    def current_option_keys(group, allowed)
      %i[fill fill_pattern].include?(group) ? DslHelpers.current_keywords(allowed, DslHelpers::FILL_KEYWORDS) : allowed
    end

    def unknown_option_message(key, allowed, kind)
      return "Unknown #{kind} :pattern; use :pattern_type (valid: #{allowed.map(&:inspect).join(", ")})" if key == :pattern && ["fill: option", "fill_pattern: option"].include?(kind)
      return "Unknown fill: option :color; use :foreground_color (valid: #{allowed.map(&:inspect).join(", ")})" if key == :color && kind == "fill: option"

      suggestion = DslHelpers.closest_name(key, allowed)
      message = "Unknown #{kind} #{key.inspect}"
      message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
      message << " (valid: #{allowed.map(&:inspect).join(", ")})"
    end

    def resolve_color(color)
      self.class.resolve_color(color)
    end

    #: (Symbol side) -> Elements::BorderSide?
    def border_side(side)
      props = @border_props[side]
      props && Elements::BorderSide.new(**props)
    end

    #: (Symbol side, (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil) value) -> (Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide | bool | nil)
    def assign_border_side(side, value)
      if [nil, false].include?(value)
        @border_props.delete(side)
        return nil
      end

      entry, = normalize_border_entry(value, context: "StyleBuilder#border_#{side}=")
      @border_props[side] = entry
      value
    end

    # Sets the directions of the diagonal line from the options given with it, and clears the ones not given.
    #: (Hash[Symbol, untyped]? opts) -> void
    def assign_diagonal_directions(opts)
      { up: :diagonal_up, down: :diagonal_down }.each do |option, name|
        if opts&.dig(option)
          @border_props[name] = true
        else
          @border_props.delete(name)
        end
      end
    end

    #: ((Symbol | Integer | Hash[Symbol, untyped] | Elements::BorderSide) value, context: String, ?diagonal: bool) -> [Hash[Symbol, untyped], Hash[Symbol, untyped]?]
    def normalize_border_entry(value, context:, diagonal: false)
      # A border side as its reader returns it.
      value = value.to_h if value.is_a?(Elements::BorderSide)
      if value.is_a?(Hash)
        allowed = diagonal ? BORDER_DIAGONAL_KEYS : BORDER_SIDE_KEYS
        opts = DslHelpers.validate_allowed_keywords(value, allowed: allowed, context: context)
        style_val = opts.key?(:style) && !opts[:style].nil? ? opts[:style] : :thin
        entry = { style: self.class.border_style!(style_val) } #: Hash[Symbol, untyped]
        entry[:color] = Elements::Color.normalize(opts[:color]) if opts[:color]
        [entry, opts]
      else
        [{ style: self.class.border_style!(value) }, nil]
      end
    end

    #: (untyped writer) -> Hash[Symbol, untyped]
    def register_components(writer)
      # An option given as nil is not set, and a flag of an alignment that is false is the default.
      font = @font_props.compact
      alignment = @alignment.select { |_name, value| value }
      protection = @protection.compact
      font_id = font.any? ? writer.add_font(**font) : 0
      fill_id = @fill_props.any? ? writer.add_fill(**@fill_props) : 0
      border_id = @border_props.any? ? writer.add_border(**@border_props) : 0
      resolved_num_fmt_id = @num_fmt_id.is_a?(String) ? writer.add_number_format(@num_fmt_id) : @num_fmt_id

      opts = {
        num_fmt_id: resolved_num_fmt_id,
        font_id: font_id,
        fill_id: fill_id,
        border_id: border_id
      }
      opts[:alignment] = alignment if alignment.any?
      opts[:protection] = protection if protection.any?
      opts
    end

    #: (untyped writer, name: String, ?builtin_id: Integer?, ?i_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?) -> [Integer, Integer]
    def register_named_cell_style_with(writer, name:, builtin_id: nil, i_level: nil, hidden: nil, custom_builtin: nil)
      opts = register_components(writer)
      xf_id = writer.add_named_cell_style(
        name: name,
        num_fmt_id: opts[:num_fmt_id] || 0,
        font_id: opts[:font_id],
        fill_id: opts[:fill_id],
        border_id: opts[:border_id],
        alignment: opts[:alignment],
        protection: opts[:protection],
        builtin_id: builtin_id,
        i_level: i_level,
        hidden: hidden,
        custom_builtin: custom_builtin
      )
      style_id = writer.add_cell_style(**opts, xf_id: xf_id)
      [xf_id, style_id]
    end
  end

  # The order in which the styles of an {Xlsxrb.build} workbook are defined, shared by
  # the workbook builder and its sheet builders. A row records the clock when it is
  # added, so that it uses the definitions made before it, as a row written by
  # {StreamWriter} does.
  #
  # @api private
  class StyleLog # :nodoc: all
    # Number of definitions so far.
    attr_reader :clock #: Integer
    # Each name's definitions, as [clock, builder] pairs in the order they were made.
    attr_reader :definitions #: Hash[String, Array[[Integer, StyleBuilder]]]

    #: () -> void
    def initialize
      @clock = 0
      @definitions = {}
    end

    #: (String name, StyleBuilder builder) -> void
    def record(name, builder)
      @clock += 1
      (@definitions[name] ||= []) << [@clock, builder]
    end

    # Returns the latest definition of the name, or nil.
    #: (String name) -> StyleBuilder?
    def last(name)
      @definitions[name]&.last&.last
    end
  end
end
