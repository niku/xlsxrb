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

    BORDER_STYLES = {
      none: :none,
      thin: :thin,
      medium: :medium,
      dashed: :dashed,
      dotted: :dotted,
      thick: :thick,
      double: :double,
      hair: :hair,
      medium_dashed: :mediumDashed,
      mediumdashed: :mediumDashed,
      mediumDashed: :mediumDashed,
      dash_dot: :dashDot,
      dashdot: :dashDot,
      dashDot: :dashDot,
      medium_dash_dot: :mediumDashDot,
      mediumdashdot: :mediumDashDot,
      mediumDashDot: :mediumDashDot,
      dash_dot_dot: :dashDotDot,
      dashdotdot: :dashDotDot,
      dashDotDot: :dashDotDot,
      medium_dash_dot_dot: :mediumDashDotDot,
      mediumdashdotdot: :mediumDashDotDot,
      mediumDashDotDot: :mediumDashDotDot,
      slant_dash_dot: :slantDashDot,
      slantdashdot: :slantDashDot,
      slantDashDot: :slantDashDot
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
      8 => :mediumDashed,
      9 => :dashDot,
      10 => :mediumDashDot,
      11 => :dashDotDot,
      12 => :mediumDashDotDot,
      13 => :slantDashDot
    }.freeze

    # Mapping from Ruby underline option symbols to OpenXML underline attribute strings.
    UNDERLINE_MAP = {
      single: "single",
      double: "double",
      single_accounting: "singleAccounting",
      double_accounting: "doubleAccounting",
      none: "none"
    }.freeze

    # Mapping from Ruby vertical alignment symbols to OpenXML vertAlign strings.
    VERT_ALIGN_MAP = {
      superscript: "superscript",
      super: "superscript",
      subscript: "subscript",
      sub: "subscript",
      baseline: "baseline"
    }.freeze
    private_constant :COLORS, :CSS_COLORS, :BORDER_STYLES, :BORDER_INDEX_MAP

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

    # Normalizes a border style symbol, string, or integer index to an OOXML ST_BorderStyle symbol.
    #
    # @example
    #   StyleBuilder.normalize_border_style(:border_thin)      #=> :thin
    #   StyleBuilder.normalize_border_style(1)                 #=> :thin
    #   StyleBuilder.normalize_border_style(:medium_dashed)    #=> :mediumDashed
    #   StyleBuilder.normalize_border_style("double")          #=> :double
    #   StyleBuilder.normalize_border_style(0)                 #=> :none
    #
    # @param style [Symbol, String, Integer, nil]
    # @return [Symbol, nil]
    # @api private
    #: (Symbol | String | Integer | nil style) -> Symbol?
    def self.normalize_border_style(style)
      return nil if style.nil?

      return BORDER_INDEX_MAP[style] if style.is_a?(Integer)

      str = style.to_s.sub(/^border_/, "")
      sym = str.to_sym
      BORDER_STYLES[sym] || BORDER_STYLES[str.downcase.to_sym]
    end

    # Normalizes a border style like normalize_border_style, raising ArgumentError for a style
    # that is not one of the ST_BorderStyle values or their snake_case spellings.
    #
    # @param style [Symbol, String, Integer]
    # @return [String]
    # @api private
    #: (Symbol | String | Integer style) -> String
    def self.border_style!(style)
      normalized = normalize_border_style(style)
      return normalized.to_s if normalized

      suggestion = DidYouMean::SpellChecker.new(dictionary: BORDER_STYLES.keys.map(&:to_s)).correct(style.to_s).first
      message = "unknown border style: #{style.inspect}"
      message += "; did you mean #{BORDER_STYLES[suggestion.to_sym].inspect}?" if suggestion
      raise ArgumentError, message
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
      @name = name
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

    BORDER_SIDE_KEYS = %i[style color].freeze
    BORDER_DIAGONAL_KEYS = %i[style color up down].freeze
    private_constant :BORDER_SIDE_KEYS, :BORDER_DIAGONAL_KEYS

    # Top-level keys accepted by #apply_options!.
    OPTION_KEYS = %i[
      font bold italic font_size font_name font_color underline strike outline shadow condense extend vert_align vertical_align superscript subscript
      fill fill_color fill_pattern fill_gradient
      border border_all border_left border_right border_top border_bottom border_start border_end border_vertical border_horizontal border_outline
      number_format
      alignment align_horizontal align_vertical wrap_text text_rotation indent shrink_to_fit
      protection locked hidden
    ].freeze

    # Keys accepted inside the nested option hashes.
    NESTED_OPTION_KEYS = {
      font: %i[bold italic size name color underline strike outline shadow condense extend vert_align vertical_align superscript subscript].freeze,
      fill: %i[color pattern fg_color bg_color].freeze,
      fill_pattern: %i[pattern fg_color bg_color].freeze,
      border: %i[all left right top bottom diagonal start end vertical horizontal outline].freeze,
      alignment: %i[horizontal vertical wrap_text text_rotation indent shrink_to_fit reading_order justify_last_line relative_indent].freeze,
      protection: %i[locked hidden].freeze
    }.freeze

    # Flat keys that the nested form of each group replaces; giving both is ambiguous.
    FLAT_KEYS_BY_GROUP = {
      font: %i[bold italic font_size font_name font_color underline strike outline shadow condense extend vert_align vertical_align superscript subscript].freeze,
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

    # Applies option-style definitions so callers can use add_style(name, **opts)
    # as an alternative to block-based fluent chaining.
    # Applies option-style definitions so callers can configure a style via Hash options.
    #
    # @deprecated Pass options to {WorkbookBuilder#style} / {StreamWriter#style} or configure via the block instead. Removed in 0.3.0.
    # @param opts [Hash] The styling options.
    # @return [self]
    # @api public
    #: (**untyped) -> self
    def apply_options!(**opts)
      Xlsxrb::Deprecation.warn("StyleBuilder#apply_options! is deprecated and will be removed in 0.3.0; pass options to style(...) or use the style block instead.")
      apply_options_internal!(**opts)
    end

    #: (**untyped) -> self
    def apply_options_internal!(**opts)
      check_options!(opts)

      if opts.key?(:font)
        font_opts = opts[:font] || {}
        self.bold = font_opts[:bold] if font_opts.key?(:bold)
        self.italic = font_opts[:italic] if font_opts.key?(:italic)
        self.font_size = font_opts[:size] if font_opts.key?(:size)
        self.font_name = font_opts[:name] if font_opts.key?(:name)
        self.font_color = font_opts[:color] if font_opts.key?(:color)
        self.underline = font_opts[:underline] if font_opts.key?(:underline)
        self.strike = font_opts[:strike] if font_opts.key?(:strike)
        self.outline = font_opts[:outline] if font_opts.key?(:outline)
        self.shadow = font_opts[:shadow] if font_opts.key?(:shadow)
        self.condense = font_opts[:condense] if font_opts.key?(:condense)
        self.extend = font_opts[:extend] if font_opts.key?(:extend)
        self.vertical_align = font_opts[:vertical_align] if font_opts.key?(:vertical_align)
        self.vertical_align = font_opts[:vert_align] if font_opts.key?(:vert_align)
        self.superscript = font_opts[:superscript] if font_opts.key?(:superscript)
        self.subscript = font_opts[:subscript] if font_opts.key?(:subscript)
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
        self.vertical_align = opts[:vertical_align] if opts.key?(:vertical_align)
        self.vertical_align = opts[:vert_align] if opts.key?(:vert_align)
        self.superscript = opts[:superscript] if opts.key?(:superscript)
        self.subscript = opts[:subscript] if opts.key?(:subscript)
      end

      if opts.key?(:fill)
        fill_opts = opts[:fill] || {}
        if fill_opts.key?(:color)
          self.fill_color = fill_opts[:color]
        else
          fill_pattern(
            fill_opts[:pattern] || "solid",
            fg_color: fill_opts[:fg_color],
            bg_color: fill_opts[:bg_color]
          )
        end
      else
        self.fill_color = opts[:fill_color] if opts.key?(:fill_color)
        if opts.key?(:fill_pattern)
          pattern = opts[:fill_pattern] || {}
          fill_pattern(
            pattern[:pattern] || "solid",
            fg_color: pattern[:fg_color],
            bg_color: pattern[:bg_color]
          )
        end
      end
      fill_gradient(**opts[:fill_gradient]) if opts.key?(:fill_gradient) && opts[:fill_gradient]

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

    # Configures multiple font properties at once or returns font properties.
    # @param opts [Hash] The font properties.
    # @return [Hash, void]
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (**untyped) -> void
    def font(**opts)
      return @font_props if opts.empty?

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
      self.vertical_align = opts[:vertical_align] if opts.key?(:vertical_align)
      self.vertical_align = opts[:vert_align] if opts.key?(:vert_align)
      self.superscript = opts[:superscript] if opts.key?(:superscript)
      self.subscript = opts[:subscript] if opts.key?(:subscript)
      nil
    end

    # Sets font options.
    # @param opts [Hash]
    # @return [Hash]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def font=(opts)
      font(**opts)
      opts
    end

    # Sets the font to bold.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def bold=(value)
      @font_props[:bold] = value ? true : false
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
      @font_props[:italic] = value ? true : false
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
      @font_props[:outline] = value ? true : false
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
      @font_props[:shadow] = value ? true : false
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
      @font_props[:condense] = value ? true : false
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
      @font_props[:extend] = value ? true : false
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
      val = size_value.is_a?(Float) && (size_value % 1).zero? ? size_value.to_i : size_value
      @font_props[:size] = val
      size_value
    end

    # Gets the font name.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def font_name
      @font_props[:name]
    end

    # Sets the font name.
    # @param name [String]
    # @return [String]
    # @api public
    #: (String name) -> String
    def font_name=(name)
      @font_props[:name] = name
    end

    # Gets the font color.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def font_color
      @font_props[:color]
    end

    # Sets the font color.
    # @param color [String, Symbol]
    # @return [String, Symbol]
    # @api public
    #: (String | Symbol color) -> (String | Symbol)
    def font_color=(color)
      @font_props[:color] = resolve_color(color)
      color
    end

    # Gets the font underline style.
    # @return [String, Symbol, Boolean, nil]
    # @api public
    #: () -> (String | Symbol | bool | nil)
    def underline
      @font_props[:underline]
    end

    # Sets the font underline style.
    # @param val [String, Symbol, Boolean]
    # @return [String, Symbol, Boolean]
    # @api public
    #: (String | Symbol | bool val) -> (String | Symbol | bool)
    def underline=(val)
      mapped = if [true, "single"].include?(val)
                 "single"
               elsif val == false
                 nil
               else
                 UNDERLINE_MAP[val.to_sym] || val.to_s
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
      @font_props[:strike] = value ? true : false
    end

    # Returns whether strikethrough is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def strike?
      @font_props[:strike] ? true : false
    end

    # Gets the vertical alignment of the font.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def vertical_align
      @font_props[:vert_align]
    end

    # Sets the vertical alignment of the font.
    # @param val [String, Symbol, nil] Vertical alignment (:superscript, :subscript, :baseline, or nil).
    # @return [String, Symbol, nil]
    # @raise [ArgumentError] If +val+ is not a recognized vertical alignment value.
    # @api public
    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def vertical_align=(val)
      if val.nil?
        @font_props.delete(:vert_align)
      else
        mapped = val.respond_to?(:to_sym) ? VERT_ALIGN_MAP[val.to_sym] : nil
        unless mapped
          allowed = VERT_ALIGN_MAP.keys.map(&:inspect).join(", ")
          raise ArgumentError, "Invalid vertical_align: #{val.inspect}. Expected one of #{allowed}"
        end

        @font_props[:vert_align] = mapped
      end
      val
    end

    # Gets the vertical alignment of the font.
    # @deprecated Use {#vertical_align} instead. Removed in 0.3.0.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def vert_align
      Deprecation.warn("StyleBuilder#vert_align is deprecated and will be removed in 0.3.0; use vertical_align instead.", uplevel: 1)
      vertical_align
    end

    # Sets the vertical alignment of the font.
    # @deprecated Use {#vertical_align=} instead. Removed in 0.3.0.
    # @param val [String, Symbol, nil]
    # @return [String, Symbol, nil]
    # @api public
    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def vert_align=(val)
      Deprecation.warn("StyleBuilder#vert_align= is deprecated and will be removed in 0.3.0; use vertical_align= instead.", uplevel: 1)
      self.vertical_align = val
    end

    # Sets the font to superscript.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def superscript=(val)
      if val
        @font_props[:vert_align] = "superscript"
      elsif @font_props[:vert_align] == "superscript"
        @font_props.delete(:vert_align)
      end
      val
    end

    # Returns whether superscript is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def superscript?
      @font_props[:vert_align] == "superscript"
    end

    # Sets the font to subscript.
    # @param val [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool val) -> bool
    def subscript=(val)
      if val
        @font_props[:vert_align] = "subscript"
      elsif @font_props[:vert_align] == "subscript"
        @font_props.delete(:vert_align)
      end
      val
    end

    # Returns whether subscript is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def subscript?
      @font_props[:vert_align] == "subscript"
    end

    # --- Fill Properties ---

    # Sets or gets the fill pattern.
    # @param pattern [String, Symbol, nil] The pattern type.
    # @param fg_color [String, Symbol, nil] The foreground color.
    # @param bg_color [String, Symbol, nil] The background color.
    # @return [String, Symbol, void, nil]
    # @api public
    #: () -> (String | Symbol | nil)
    #: (?untyped pattern, ?fg_color: String | Symbol | nil, ?bg_color: String | Symbol | nil) -> void
    def fill_pattern(pattern = nil, fg_color: nil, bg_color: nil)
      return @fill_props[:pattern] if pattern.nil? && fg_color.nil? && bg_color.nil?

      @fill_props.delete(:gradient)
      @fill_props[:pattern] = pattern if pattern
      @fill_props[:fg_color] = resolve_color(fg_color) if fg_color
      @fill_props[:bg_color] = resolve_color(bg_color) if bg_color
      nil
    end

    # Sets the fill pattern.
    # @param pattern [String, Symbol, Hash]
    # @return [Object]
    # @api public
    #: (untyped pattern) -> untyped
    def fill_pattern=(pattern)
      if pattern.is_a?(Hash)
        validated = DslHelpers.validate_allowed_keywords(pattern, allowed: NESTED_OPTION_KEYS[:fill_pattern], context: "StyleBuilder#fill_pattern=")
        fill_pattern(validated[:pattern] || "solid", fg_color: validated[:fg_color], bg_color: validated[:bg_color])
      else
        @fill_props.delete(:gradient)
        @fill_props[:pattern] = pattern
      end
      pattern
    end

    # Gets a solid fill color.
    # @return [String, nil]
    # @api public
    #: () -> String?
    def fill_color
      @fill_props[:fg_color]
    end

    # Sets a solid fill color.
    # @param color [String, Symbol]
    # @return [String, Symbol]
    # @api public
    #: (String | Symbol color) -> (String | Symbol)
    def fill_color=(color)
      @fill_props.delete(:gradient)
      @fill_props.delete(:bg_color)
      @fill_props[:pattern] = "solid"
      @fill_props[:fg_color] = resolve_color(color)
      color
    end

    # Configures fill properties or returns current fill properties.
    # @param pattern [String, Symbol, nil]
    # @param color [String, Symbol, nil] Shorthand foreground fill color (cannot be combined with +fg_color:+).
    # @param fg_color [String, Symbol, nil]
    # @param bg_color [String, Symbol, nil]
    # @return [Hash, void]
    # @raise [ArgumentError] If both +color:+ and +fg_color:+ are supplied.
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (?pattern: untyped, ?color: String | Symbol | nil, ?fg_color: String | Symbol | nil, ?bg_color: String | Symbol | nil) -> void
    def fill(pattern: nil, color: nil, fg_color: nil, bg_color: nil)
      return @fill_props if pattern.nil? && color.nil? && fg_color.nil? && bg_color.nil?
      raise ArgumentError, "Specify either color: or fg_color: for StyleBuilder#fill, not both" if !color.nil? && !fg_color.nil?

      pat = pattern || "solid"
      fill_pattern(pat, fg_color: fg_color || color, bg_color: bg_color)
      nil
    end

    # Sets fill options.
    # @param opts [Hash, Object]
    # @return [Object]
    # @api public
    #: (untyped opts) -> untyped
    def fill=(opts)
      if opts.is_a?(Hash)
        fill(**opts)
      else
        fill(pattern: opts)
      end
      opts
    end

    # Sets or gets a gradient fill.
    # @param type [String, nil] The gradient type.
    # @param degree [Numeric, nil] The degree.
    # @param stops [Array, nil] The gradient stops.
    # @return [Hash, void, nil]
    # @api public
    #: () -> Hash[Symbol, untyped]?
    #: (?type: untyped, ?degree: Numeric | nil, ?stops: Array[untyped]?) -> void
    def fill_gradient(type: nil, degree: nil, stops: [])
      return @fill_props[:gradient] if type.nil? && degree.nil? && (stops.nil? || stops.empty?)

      @fill_props.clear
      @fill_props[:gradient] = {
        type: type,
        degree: degree,
        stops: stops
      }.compact
      nil
    end

    # --- Border Properties ---

    # Configures multiple border properties or returns current border properties.
    #
    # @param all [Hash, nil] Border options for all sides.
    # @param left [Hash, nil] Options for left border.
    # @param right [Hash, nil] Options for right border.
    # @param top [Hash, nil] Options for top border.
    # @param bottom [Hash, nil] Options for bottom border.
    # @param diagonal [Hash, nil] Options for diagonal border.
    # @param start [Hash, nil] Options for logical start border (`<start>`).
    # @param end [Hash, nil] Options for logical end border (`<end>`).
    # @param vertical [Hash, nil] Options for inner vertical border (`<vertical>`).
    # @param horizontal [Hash, nil] Options for inner horizontal border (`<horizontal>`).
    # @param outline [Boolean, nil] Whether border applies to the outer outline (`outline` attribute).
    # @return [Hash, void]
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (?all: Hash[Symbol, untyped]?, ?left: Hash[Symbol, untyped]?, ?right: Hash[Symbol, untyped]?, ?top: Hash[Symbol, untyped]?, ?bottom: Hash[Symbol, untyped]?, ?diagonal: Hash[Symbol, untyped]?, ?start: Hash[Symbol, untyped]?, ?end: Hash[Symbol, untyped]?, ?vertical: Hash[Symbol, untyped]?, ?horizontal: Hash[Symbol, untyped]?, ?outline: bool?) -> void
    def border(all: nil, left: nil, right: nil, top: nil, bottom: nil, diagonal: nil, start: nil, end: nil, vertical: nil, horizontal: nil, outline: nil)
      end_side = binding.local_variable_get(:end)
      if all.nil? && left.nil? && right.nil? && top.nil? && bottom.nil? && diagonal.nil? &&
         start.nil? && end_side.nil? && vertical.nil? && horizontal.nil? && outline.nil?
        return @border_props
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
    # @param opts [Hash]
    # @return [Hash]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def border=(opts)
      border(**opts)
      opts
    end

    # Sets all outer borders (left, right, top, bottom) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_all=(value)
      if value.nil?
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

    # Sets all borders.
    # @deprecated Use {#border_all=} or {#border} instead. Removed in 0.3.0.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_all(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_all is deprecated and will be removed in 0.3.0; use border_all= or border(all: ...) instead.", uplevel: 1)
      self.border_all = { style: style, color: color }
      nil
    end

    # Sets the left border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_left=(value)
      assign_border_side(:left, value)
    end

    # Sets the left border.
    # @deprecated Use {#border_left=} or {#border} instead. In 0.3.0, border_left becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_left(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_left with arguments is deprecated; use border_left= or border(left: ...) instead (in 0.3.0, border_left becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:left, { style: style, color: color })
      nil
    end

    # Sets the right border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_right=(value)
      assign_border_side(:right, value)
    end

    # Sets the right border.
    # @deprecated Use {#border_right=} or {#border} instead. In 0.3.0, border_right becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_right(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_right with arguments is deprecated; use border_right= or border(right: ...) instead (in 0.3.0, border_right becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:right, { style: style, color: color })
      nil
    end

    # Sets the top border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_top=(value)
      assign_border_side(:top, value)
    end

    # Sets the top border.
    # @deprecated Use {#border_top=} or {#border} instead. In 0.3.0, border_top becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_top(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_top with arguments is deprecated; use border_top= or border(top: ...) instead (in 0.3.0, border_top becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:top, { style: style, color: color })
      nil
    end

    # Sets the bottom border from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_bottom=(value)
      assign_border_side(:bottom, value)
    end

    # Sets the bottom border.
    # @deprecated Use {#border_bottom=} or {#border} instead. In 0.3.0, border_bottom becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_bottom(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_bottom with arguments is deprecated; use border_bottom= or border(bottom: ...) instead (in 0.3.0, border_bottom becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:bottom, { style: style, color: color })
      nil
    end

    # Sets the diagonal border from a style value, option hash (+{ style:, color:, up:, down: }+), or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, option hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_diagonal=(value)
      if value.nil?
        @border_props.delete(:diagonal)
        @border_props.delete(:diagonal_up)
        @border_props.delete(:diagonal_down)
      else
        entry, opts = normalize_border_entry(value, context: "StyleBuilder#border_diagonal=", diagonal: true)
        @border_props[:diagonal] = entry
        if opts&.dig(:up)
          @border_props[:diagonal_up] = true
        else
          @border_props.delete(:diagonal_up)
        end
        if opts&.dig(:down)
          @border_props[:diagonal_down] = true
        else
          @border_props.delete(:diagonal_down)
        end
      end
      value
    end

    # rubocop:disable Naming/MethodParameterName
    # Sets diagonal borders.
    # @deprecated Use {#border_diagonal=} or {#border} instead. In 0.3.0, border_diagonal becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @param up [Boolean] Diagonal up.
    # @param down [Boolean] Diagonal down.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil, ?up: bool, ?down: bool) -> void
    def border_diagonal(style: "thin", color: nil, up: false, down: false)
      Deprecation.warn("StyleBuilder#border_diagonal with arguments is deprecated; use border_diagonal= or border(diagonal: ...) instead (in 0.3.0, border_diagonal becomes a 0-arg getter).", uplevel: 1)
      self.border_diagonal = { style: style, color: color, up: up, down: down }
      nil
    end
    # rubocop:enable Naming/MethodParameterName

    # Sets the logical start border (`<start>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_start=(value)
      assign_border_side(:start, value)
    end

    # Sets the logical start border (`<start>`).
    # @deprecated Use {#border_start=} or {#border} instead. In 0.3.0, border_start becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_start(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_start with arguments is deprecated; use border_start= or border(start: ...) instead (in 0.3.0, border_start becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:start, { style: style, color: color })
      nil
    end

    # Sets the logical end border (`<end>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_end=(value)
      assign_border_side(:end, value)
    end

    # Sets the logical end border (`<end>`).
    # @deprecated Use {#border_end=} or {#border} instead. In 0.3.0, border_end becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_end(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_end with arguments is deprecated; use border_end= or border(end: ...) instead (in 0.3.0, border_end becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:end, { style: style, color: color })
      nil
    end

    # Sets the inner vertical border (`<vertical>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_vertical=(value)
      assign_border_side(:vertical, value)
    end

    # Sets the inner vertical border (`<vertical>`).
    # @deprecated Use {#border_vertical=} or {#border} instead. In 0.3.0, border_vertical becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_vertical(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_vertical with arguments is deprecated; use border_vertical= or border(vertical: ...) instead (in 0.3.0, border_vertical becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:vertical, { style: style, color: color })
      nil
    end

    # Sets the inner horizontal border (`<horizontal>`) from a style value, option hash, or nil to clear.
    # @param value [String, Symbol, Integer, Hash, nil] Border style, +{ style:, color: }+ hash, or nil.
    # @return [String, Symbol, Integer, Hash, nil]
    # @api public
    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_horizontal=(value)
      assign_border_side(:horizontal, value)
    end

    # Sets the inner horizontal border (`<horizontal>`).
    # @deprecated Use {#border_horizontal=} or {#border} instead. In 0.3.0, border_horizontal becomes a 0-arg getter.
    # @param style [String, Symbol, Integer] The border style.
    # @param color [String, Symbol, nil] The color.
    # @return [void]
    # @api public
    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_horizontal(style: "thin", color: nil)
      Deprecation.warn("StyleBuilder#border_horizontal with arguments is deprecated; use border_horizontal= or border(horizontal: ...) instead (in 0.3.0, border_horizontal becomes a 0-arg getter).", uplevel: 1)
      assign_border_side(:horizontal, { style: style, color: color })
      nil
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
      @border_props[:outline] = value ? true : false
    end

    # Sets whether border applies to the outer outline (`outline` attribute on `<border>`).
    # @deprecated Use {#border_outline=} instead. Removed in 0.3.0.
    # @param value [Boolean] Whether outline border behavior is enabled.
    # @return [void]
    # @api public
    #: (?bool value) -> void
    # rubocop:disable Style/OptionalBooleanParameter
    def border_outline(value = true)
      Deprecation.warn("StyleBuilder#border_outline is deprecated and will be removed in 0.3.0; use border_outline= instead.", uplevel: 1)
      self.border_outline = value
      nil
    end
    # rubocop:enable Style/OptionalBooleanParameter

    # --- Alignment Properties ---

    # Configures or returns alignment properties.
    # When called with 0 arguments/keywords, returns the current alignment Hash.
    # When called with keyword arguments, merges the properties and returns nil.
    #
    # @param horizontal [String, Symbol, nil] Horizontal alignment (:left, :center, :right, :fill, :justify, etc.).
    # @param vertical [String, Symbol, nil] Vertical alignment (:top, :center, :bottom, :justify, :distributed).
    # @param wrap_text [Boolean, nil] Whether to wrap text within the cell.
    # @param text_rotation [Integer, nil] Text rotation in degrees (0-180 or 255 for vertical).
    # @param indent [Integer, nil] Indentation level (0-250).
    # @param shrink_to_fit [Boolean, nil] Whether to shrink text to fit cell width.
    # @param reading_order [Integer, nil] Reading order (0: context, 1: left-to-right, 2: right-to-left).
    # @param justify_last_line [Boolean, nil] Whether to justify the last line of text.
    # @param relative_indent [Integer, nil] Relative indentation level.
    # @return [Hash, void]
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (?horizontal: (String | Symbol)?, ?vertical: (String | Symbol)?, ?wrap_text: bool?, ?text_rotation: Integer?, ?indent: Integer?, ?shrink_to_fit: bool?, ?reading_order: Integer?, ?justify_last_line: bool?, ?relative_indent: Integer?) -> void
    def alignment(horizontal: nil, vertical: nil, wrap_text: nil, text_rotation: nil, indent: nil, shrink_to_fit: nil, reading_order: nil, justify_last_line: nil, relative_indent: nil)
      return @alignment if horizontal.nil? && vertical.nil? && wrap_text.nil? && text_rotation.nil? && indent.nil? && shrink_to_fit.nil? && reading_order.nil? && justify_last_line.nil? && relative_indent.nil?

      self.align_horizontal = horizontal unless horizontal.nil?
      self.align_vertical = vertical unless vertical.nil?
      self.wrap_text = wrap_text unless wrap_text.nil?
      self.text_rotation = text_rotation unless text_rotation.nil?
      self.indent = indent unless indent.nil?
      self.shrink_to_fit = shrink_to_fit unless shrink_to_fit.nil?
      @alignment[:reading_order] = reading_order unless reading_order.nil?
      @alignment[:justify_last_line] = justify_last_line unless justify_last_line.nil?
      @alignment[:relative_indent] = relative_indent unless relative_indent.nil?
      nil
    end

    # Sets alignment options.
    #
    # @param opts [Hash]
    # @return [Hash]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def alignment=(opts)
      alignment(**opts)
      opts
    end

    # Gets horizontal alignment.
    # @return [String, Symbol, nil]
    # @api public
    #: () -> (String | Symbol | nil)
    def align_horizontal
      @alignment[:horizontal]
    end

    # Sets horizontal alignment.
    # @param value [String, Symbol]
    # @return [String, Symbol]
    # @api public
    #: (String | Symbol value) -> (String | Symbol)
    def align_horizontal=(value)
      @alignment[:horizontal] = value
    end

    # Gets vertical alignment.
    # @return [String, Symbol, nil]
    # @api public
    #: () -> (String | Symbol | nil)
    def align_vertical
      @alignment[:vertical]
    end

    # Sets vertical alignment.
    # @param value [String, Symbol]
    # @return [String, Symbol]
    # @api public
    #: (String | Symbol value) -> (String | Symbol)
    def align_vertical=(value)
      @alignment[:vertical] = value
    end

    # Sets text wrapping.
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def wrap_text=(value)
      @alignment[:wrap_text] = value ? true : false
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
      @alignment[:shrink_to_fit] = value ? true : false
    end

    # Returns whether shrink to fit is enabled.
    # @return [Boolean]
    # @api public
    #: () -> bool
    def shrink_to_fit?
      @alignment[:shrink_to_fit] ? true : false
    end

    # Gets text rotation.
    # @return [Numeric, nil]
    # @api public
    #: () -> (Numeric | nil)
    def text_rotation
      @alignment[:text_rotation]
    end

    # Sets text rotation.
    # @param value [Numeric]
    # @return [Numeric]
    # @api public
    #: (Numeric value) -> Numeric
    def text_rotation=(value)
      @alignment[:text_rotation] = value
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
      @alignment[:indent] = value.to_i
    end

    # --- Protection Properties ---

    # Configures or returns cell protection properties.
    # When called with 0 arguments/keywords, returns the current protection Hash.
    # When called with keyword arguments, merges the properties and returns nil.
    #
    # @param locked [Boolean, nil]
    # @param hidden [Boolean, nil]
    # @return [Hash, void]
    # @api public
    #: () -> Hash[Symbol, untyped]
    #: (?locked: bool?, ?hidden: bool?) -> void
    def protection(locked: nil, hidden: nil)
      return @protection if locked.nil? && hidden.nil?

      self.locked = locked unless locked.nil?
      self.hidden = hidden unless hidden.nil?
      nil
    end

    # Sets protection options.
    #
    # @param opts [Hash]
    # @return [Hash]
    # @api public
    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def protection=(opts)
      protection(**opts)
      opts
    end

    # Sets whether the cell is locked.
    #
    # @param value [Boolean]
    # @return [Boolean]
    # @api public
    #: (bool value) -> bool
    def locked=(value)
      @protection[:locked] = value ? true : false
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
      @protection[:hidden] = value ? true : false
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
      @num_fmt_id
    end

    # Sets the number format.
    # @param num_fmt_id [String, Integer]
    # @return [String, Integer]
    # @api public
    #: (String | Integer num_fmt_id) -> (String | Integer)
    def number_format=(num_fmt_id)
      @num_fmt_id = num_fmt_id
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
    #: () -> Array[untyped]
    def format_signature
      [@font_props, @fill_props, @border_props, @num_fmt_id, @alignment, @protection]
    end

    private

    # Raises ArgumentError for option keys #apply_options! does not know, and for a nested
    # group (font:, fill:, ...) given together with its flat keys, which would be ignored.
    #: (Hash[Symbol, untyped] opts) -> void
    def check_options!(opts)
      opts.each_key { |key| raise ArgumentError, unknown_option_message(key, OPTION_KEYS, "style option") unless OPTION_KEYS.include?(key) }

      NESTED_OPTION_KEYS.each do |group, allowed|
        nested = opts[group]
        next unless nested.is_a?(Hash)

        nested.each_key { |key| raise ArgumentError, unknown_option_message(key, allowed, "#{group}: option") unless allowed.include?(key) }
      end

      FLAT_KEYS_BY_GROUP.each do |group, flat_keys|
        next unless opts.key?(group)

        mixed = flat_keys.select { |key| opts.key?(key) }
        next if mixed.empty?

        raise ArgumentError, "Give #{group} options either as #{group}: { ... } or as flat keys, not both (got #{group}: and #{mixed.map(&:inspect).join(", ")})"
      end
    end

    def unknown_option_message(key, allowed, kind)
      suggestion = DslHelpers.closest_name(key, allowed)
      message = "Unknown #{kind} #{key.inspect}"
      message << "; did you mean #{suggestion.to_sym.inspect}?" if suggestion
      message << " (valid: #{allowed.map(&:inspect).join(", ")})"
    end

    def resolve_color(color)
      self.class.resolve_color(color)
    end

    #: (Symbol side, (String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def assign_border_side(side, value)
      if value.nil?
        @border_props.delete(side)
        return nil
      end

      entry, = normalize_border_entry(value, context: "StyleBuilder#border_#{side}=")
      @border_props[side] = entry
      value
    end

    #: ((String | Symbol | Integer | Hash[Symbol, untyped]) value, context: String, ?diagonal: bool) -> [Hash[Symbol, untyped], Hash[Symbol, untyped]?]
    def normalize_border_entry(value, context:, diagonal: false)
      if value.is_a?(Hash)
        allowed = diagonal ? BORDER_DIAGONAL_KEYS : BORDER_SIDE_KEYS
        opts = DslHelpers.validate_allowed_keywords(value, allowed: allowed, context: context)
        style_val = opts.key?(:style) && !opts[:style].nil? ? opts[:style] : "thin"
        entry = { style: self.class.border_style!(style_val) } #: Hash[Symbol, untyped]
        entry[:color] = resolve_color(opts[:color]) if opts[:color]
        [entry, opts]
      else
        [{ style: self.class.border_style!(value) }, nil]
      end
    end

    #: (untyped writer) -> Hash[Symbol, untyped]
    def register_components(writer)
      font_id = @font_props.any? ? writer.add_font(**@font_props) : 0
      fill_id = @fill_props.any? ? writer.add_fill(**@fill_props) : 0
      border_id = @border_props.any? ? writer.add_border(**@border_props) : 0
      resolved_num_fmt_id = @num_fmt_id.is_a?(String) ? writer.add_number_format(@num_fmt_id) : @num_fmt_id

      opts = {
        num_fmt_id: resolved_num_fmt_id,
        font_id: font_id,
        fill_id: fill_id,
        border_id: border_id
      }
      opts[:alignment] = @alignment if @alignment.any?
      opts[:protection] = @protection if @protection.any?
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

  # What +style+ returns in the 0.2 series, in place of the definition it records. It
  # forwards every public method to that definition, so changes still reach it, and warns
  # on first use at the caller's line.
  #
  # @deprecated Configure a style with options or in the block given to +style+. In version
  #   0.3.0, +style+ will return nil (ADR 0010).
  # @api public
  class ReturnedStyleBuilder < StyleBuilder
    DEPRECATION_MESSAGE = "Using the value that style returns is deprecated; configure the style with options " \
                          "or in the block given to style. In version 0.3.0, style will return nil." # :nodoc:

    # @api private
    #: (StyleBuilder definition) -> void
    def initialize(definition) # :nodoc: # rubocop:disable Lint/MissingSuper
      @definition = definition
      @warned = false
    end

    #: () -> (String | Symbol)?
    def name = definition_for_use.name # :nodoc:

    #: () -> Hash[Symbol, untyped]
    def font_props = definition_for_use.font_props

    #: () -> Hash[Symbol, untyped]
    def fill_props = definition_for_use.fill_props

    #: () -> Hash[Symbol, untyped]
    def border_props = definition_for_use.border_props

    #: (String name, String | Integer number_format) -> StyleBuilder
    def with_number_format(name, number_format) = definition_for_use.with_number_format(name, number_format)

    #: (**untyped) -> self
    def apply_options!(**opts)
      definition_for_use.__send__(:apply_options_internal!, **opts)
      self
    end

    #: () -> Hash[Symbol, untyped]
    #: (**untyped) -> void
    def font(**opts) = definition_for_use.font(**opts)

    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def font=(opts)
      definition_for_use.font = opts
    end

    #: (bool value) -> bool
    def bold=(value)
      definition_for_use.bold = value
    end

    #: () -> bool
    def bold? = definition_for_use.bold?

    #: (bool value) -> bool
    def italic=(value)
      definition_for_use.italic = value
    end

    #: () -> bool
    def italic? = definition_for_use.italic?

    #: (bool value) -> bool
    def outline=(value)
      definition_for_use.outline = value
    end

    #: () -> bool
    def outline? = definition_for_use.outline?

    #: (bool value) -> bool
    def shadow=(value)
      definition_for_use.shadow = value
    end

    #: () -> bool
    def shadow? = definition_for_use.shadow?

    #: (bool value) -> bool
    def condense=(value)
      definition_for_use.condense = value
    end

    #: () -> bool
    def condense? = definition_for_use.condense?

    #: (bool value) -> bool
    def extend=(value)
      definition_for_use.extend = value
    end

    #: () -> bool
    def extend? = definition_for_use.extend?

    #: () -> (Integer | Float | nil)
    def font_size = definition_for_use.font_size

    #: (Numeric size_value) -> Numeric
    def font_size=(size_value)
      definition_for_use.font_size = size_value
    end

    #: () -> String?
    def font_name = definition_for_use.font_name

    #: (String name) -> String
    def font_name=(name)
      definition_for_use.font_name = name
    end

    #: () -> String?
    def font_color = definition_for_use.font_color

    #: (String | Symbol color) -> (String | Symbol)
    def font_color=(color)
      definition_for_use.font_color = color
    end

    #: () -> (String | Symbol | bool | nil)
    def underline = definition_for_use.underline

    #: (String | Symbol | bool val) -> (String | Symbol | bool)
    def underline=(val)
      definition_for_use.underline = val
    end

    #: () -> bool
    def underline? = definition_for_use.underline?

    #: (bool value) -> bool
    def strike=(value)
      definition_for_use.strike = value
    end

    #: () -> bool
    def strike? = definition_for_use.strike?

    #: () -> String?
    def vertical_align = definition_for_use.vertical_align

    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def vertical_align=(val)
      definition_for_use.vertical_align = val
    end

    #: () -> String?
    def vert_align = definition_for_use.vert_align

    #: (String | Symbol | nil val) -> (String | Symbol | nil)
    def vert_align=(val)
      definition_for_use.vert_align = val
    end

    #: (bool val) -> bool
    def superscript=(val)
      definition_for_use.superscript = val
    end

    #: () -> bool
    def superscript? = definition_for_use.superscript?

    #: (bool val) -> bool
    def subscript=(val)
      definition_for_use.subscript = val
    end

    #: () -> bool
    def subscript? = definition_for_use.subscript?

    #: () -> (String | Symbol | nil)
    #: (?untyped pattern, ?fg_color: String | Symbol | nil, ?bg_color: String | Symbol | nil) -> void
    def fill_pattern(...) = definition_for_use.fill_pattern(...)

    #: (untyped pattern) -> untyped
    def fill_pattern=(pattern)
      definition_for_use.fill_pattern = pattern
    end

    #: () -> String?
    def fill_color = definition_for_use.fill_color

    #: (String | Symbol color) -> (String | Symbol)
    def fill_color=(color)
      definition_for_use.fill_color = color
    end

    #: () -> Hash[Symbol, untyped]
    #: (?pattern: untyped, ?color: String | Symbol | nil, ?fg_color: String | Symbol | nil, ?bg_color: String | Symbol | nil) -> void
    def fill(...) = definition_for_use.fill(...)

    #: (untyped opts) -> untyped
    def fill=(opts)
      definition_for_use.fill = opts
    end

    #: (?type: untyped, ?degree: Numeric | nil, ?stops: Array[untyped]?) -> void
    def fill_gradient(...) = definition_for_use.fill_gradient(...)

    #: (?all: Hash[Symbol, untyped]?, ?left: Hash[Symbol, untyped]?, ?right: Hash[Symbol, untyped]?, ?top: Hash[Symbol, untyped]?, ?bottom: Hash[Symbol, untyped]?, ?diagonal: Hash[Symbol, untyped]?, ?start: Hash[Symbol, untyped]?, ?end: Hash[Symbol, untyped]?, ?vertical: Hash[Symbol, untyped]?, ?horizontal: Hash[Symbol, untyped]?, ?outline: bool?) -> void
    def border(...) = definition_for_use.border(...)

    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def border=(opts)
      definition_for_use.border = opts
    end

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_all=(value)
      definition_for_use.border_all = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_all(...) = definition_for_use.border_all(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_left=(value)
      definition_for_use.border_left = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_left(...) = definition_for_use.border_left(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_right=(value)
      definition_for_use.border_right = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_right(...) = definition_for_use.border_right(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_top=(value)
      definition_for_use.border_top = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_top(...) = definition_for_use.border_top(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_bottom=(value)
      definition_for_use.border_bottom = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_bottom(...) = definition_for_use.border_bottom(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_diagonal=(value)
      definition_for_use.border_diagonal = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil, ?up: bool, ?down: bool) -> void
    def border_diagonal(...) = definition_for_use.border_diagonal(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_start=(value)
      definition_for_use.border_start = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_start(...) = definition_for_use.border_start(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_end=(value)
      definition_for_use.border_end = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_end(...) = definition_for_use.border_end(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_vertical=(value)
      definition_for_use.border_vertical = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_vertical(...) = definition_for_use.border_vertical(...)

    #: ((String | Symbol | Integer | Hash[Symbol, untyped] | nil) value) -> (String | Symbol | Integer | Hash[Symbol, untyped] | nil)
    def border_horizontal=(value)
      definition_for_use.border_horizontal = value
    end

    #: (?style: String | Symbol | Integer, ?color: String | Symbol | nil) -> void
    def border_horizontal(...) = definition_for_use.border_horizontal(...)

    #: () -> bool
    def border_outline? = definition_for_use.border_outline?

    #: (bool value) -> bool
    def border_outline=(value)
      definition_for_use.border_outline = value
    end

    #: (?bool value) -> void
    def border_outline(...) = definition_for_use.border_outline(...)

    #: (?horizontal: (String | Symbol)?, ?vertical: (String | Symbol)?, ?wrap_text: bool?, ?text_rotation: Integer?, ?indent: Integer?, ?shrink_to_fit: bool?, ?reading_order: Integer?, ?justify_last_line: bool?, ?relative_indent: Integer?) -> void
    def alignment(...) = definition_for_use.alignment(...)

    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def alignment=(opts)
      definition_for_use.alignment = opts
    end

    #: () -> (String | Symbol | nil)
    def align_horizontal = definition_for_use.align_horizontal

    #: (String | Symbol value) -> (String | Symbol)
    def align_horizontal=(value)
      definition_for_use.align_horizontal = value
    end

    #: () -> (String | Symbol | nil)
    def align_vertical = definition_for_use.align_vertical

    #: (String | Symbol value) -> (String | Symbol)
    def align_vertical=(value)
      definition_for_use.align_vertical = value
    end

    #: (bool value) -> bool
    def wrap_text=(value)
      definition_for_use.wrap_text = value
    end

    #: () -> bool
    def wrap_text? = definition_for_use.wrap_text?

    #: (bool value) -> bool
    def shrink_to_fit=(value)
      definition_for_use.shrink_to_fit = value
    end

    #: () -> bool
    def shrink_to_fit? = definition_for_use.shrink_to_fit?

    #: () -> (Numeric | nil)
    def text_rotation = definition_for_use.text_rotation

    #: (Numeric value) -> Numeric
    def text_rotation=(value)
      definition_for_use.text_rotation = value
    end

    #: () -> (Integer | nil)
    def indent = definition_for_use.indent

    #: (Numeric value) -> Numeric
    def indent=(value)
      definition_for_use.indent = value
    end

    #: (?locked: bool?, ?hidden: bool?) -> void
    def protection(...) = definition_for_use.protection(...)

    #: (Hash[Symbol, untyped] opts) -> Hash[Symbol, untyped]
    def protection=(opts)
      definition_for_use.protection = opts
    end

    #: (bool value) -> bool
    def locked=(value)
      definition_for_use.locked = value
    end

    #: () -> bool
    def locked? = definition_for_use.locked?

    #: (bool value) -> bool
    def hidden=(value)
      definition_for_use.hidden = value
    end

    #: () -> bool
    def hidden? = definition_for_use.hidden?

    #: () -> (String | Integer | nil)
    def number_format = definition_for_use.number_format

    #: (String | Integer num_fmt_id) -> (String | Integer)
    def number_format=(num_fmt_id)
      definition_for_use.number_format = num_fmt_id
    end

    #: (untyped writer, ?xf_id: Integer) -> Integer
    def register_with(writer, xf_id: 0) = definition_for_use.register_with(writer, xf_id: xf_id)

    #: (StyleBuilder other) -> bool
    def same_format?(other) = definition_for_use.same_format?(other)

    protected

    # Lets StyleBuilder#same_format? compare with the definition without a warning.
    #: () -> Array[untyped]
    def format_signature = @definition.format_signature

    private

    #: () -> StyleBuilder
    def definition_for_use
      unless @warned
        @warned = true
        Deprecation.warn(DEPRECATION_MESSAGE, uplevel: 2)
      end
      @definition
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
  end
end
