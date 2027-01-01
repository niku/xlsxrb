# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Format of one part of the tables or pivot tables that have a style (<tableStyleElement>).
    #
    # @example
    #   element = Elements::TableStyleElement.new(type: :first_row_stripe, size: 2, differential_format_id: 0)
    #   element.type  #=> :first_row_stripe
    #
    # @api public
    class TableStyleElement
      include MetadataRecord

      value_attributes :type, :size, :differential_format_id

      # Part that has the format, such as +:whole_table+, +:header_row+, or +:first_row_stripe+, or nil.
      attr_reader :type #: (Symbol | String)?
      # Number of rows or columns in a stripe, or nil for 1.
      attr_reader :size #: Integer?
      # Index of the format in Styles#differential_formats, or nil.
      attr_reader :differential_format_id #: Integer?

      # @param type [Symbol, String, nil] Part that has the format.
      # @param size [Integer, nil] Number of rows or columns in a stripe.
      # @param differential_format_id [Integer, nil] Index of the format in Styles#differential_formats.
      #: (?type: (Symbol | String)?, ?size: Integer?, ?differential_format_id: Integer?) -> void
      def initialize(type: nil, size: nil, differential_format_id: nil)
        @type = Enums.from_xml(:table_style_type, type)
        @size = size
        @differential_format_id = differential_format_id
        freeze
      end
    end

    # Style of tables and pivot tables that a workbook defines (<tableStyle>).
    #
    # @example
    #   style = Elements::TableStyle.new(name: "Mine", pivot: false, elements: [{ type: :header_row, differential_format_id: 0 }])
    #   style.elements.first.type  #=> :header_row
    #   style.pivot?               #=> false
    #
    # @api public
    class TableStyle
      include MetadataRecord

      value_attributes :name, :pivot, :table, :elements
      value_lists :elements

      # Name of the style, or nil.
      attr_reader :name #: String?
      # Formats of the parts of a table.
      attr_reader :elements #: Array[Elements::TableStyleElement]

      # @param name [String, nil] Name of the style.
      # @param pivot [Boolean, nil] Whether pivot tables can have the style.
      # @param table [Boolean, nil] Whether tables can have the style.
      # @param elements [Array<Elements::TableStyleElement, Hash>, nil] Formats of the parts of a table.
      # @raise [ArgumentError] If +elements+ is not an Array of these.
      #: (?name: String?, ?pivot: bool?, ?table: bool?, ?elements: Array[Elements::TableStyleElement | Hash[Symbol, untyped]]?) -> void
      def initialize(name: nil, pivot: nil, table: nil, elements: nil)
        @name = name
        @pivot = pivot
        @table = table
        @elements = MetadataRecord.list(TableStyleElement, :elements, elements)
        freeze
      end

      # Returns whether pivot tables can have the style, as they can unless it says that they cannot.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot?
        @pivot != false
      end

      # Returns whether tables can have the style, as they can unless it says that they cannot.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def table?
        @table != false
      end
    end

    # Table styles configuration in stylesheet (<tableStyles>).
    # @api public
    class TableStyles
      include MetadataRecord

      value_attributes :default_table_style, :default_pivot_style, :styles
      value_lists :styles

      # Default table style name.
      attr_reader :default_table_style #: String?
      # Default PivotTable style name.
      attr_reader :default_pivot_style #: String?
      # Styles that the workbook defines.
      attr_reader :styles #: Array[Elements::TableStyle]

      # @param default_table_style [String, nil] Name of the style of a new table.
      # @param default_pivot_style [String, nil] Name of the style of a new pivot table.
      # @param styles [Array<Elements::TableStyle, Hash>, nil] Styles that the workbook defines.
      # @raise [ArgumentError] If +styles+ is not an Array of these.
      #: (?default_table_style: String?, ?default_pivot_style: String?, ?styles: Array[Elements::TableStyle | Hash[Symbol, untyped]]?) -> void
      def initialize(default_table_style: nil, default_pivot_style: nil, styles: nil)
        @default_table_style = default_table_style
        @default_pivot_style = default_pivot_style
        @styles = MetadataRecord.list(TableStyle, :styles, styles)
        freeze
      end
    end

    # Color palette of a stylesheet (<colors>).
    #
    # @api public
    class ColorPalette
      include MetadataRecord

      REMOVED_KEYWORDS = { mru: "use :recent" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :indexed, :recent
      value_lists :indexed, :recent

      # Indexed RGB hex color entries.
      attr_reader :indexed #: Array[String]

      # @param indexed [Array<String>, nil] Indexed RGB hex color entries.
      # @param recent [Array<Elements::Color, Hash>, nil] Most recently used colors.
      # @raise [ArgumentError] If +recent+ is not an Array of these.
      #: (?indexed: Array[String]?, ?recent: Array[Elements::Color | Hash[Symbol, untyped]]?) -> void
      def initialize(indexed: nil, recent: nil)
        @indexed = indexed || EMPTY_ARRAY
        @recent = MetadataRecord.list(Color, :recent, recent)
        freeze
      end

      # Returns the most recently used colors (<mruColors>).
      attr_reader :recent #: Array[Elements::Color]
    end

    # Font definition: a font of the stylesheet (<font>), or the font of a rich text run (<rPr>).
    # @api public
    class Font
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { sz: :size, vert_align: :vertical_align }.freeze
      private_constant :KEY_ALIASES

      value_attributes :name, :size, :bold, :italic, :underline, :strike, :color, :family, :scheme, :outline, :shadow, :condense, :extend, :vertical_align, :charset

      # Typeface name (e.g. "Calibri").
      attr_reader :name #: String?
      # Font size in points.
      attr_reader :size #: (Integer | Float | String)?
      # Underline style (:single, :double, :single_accounting, :double_accounting, :none).
      attr_reader :underline #: (Symbol | String | bool)?
      # Font color specification.
      attr_reader :color #: Elements::Color?
      # Font family numeric identifier.
      attr_reader :family #: Integer?
      # Theme font scheme (:major, :minor, :none).
      attr_reader :scheme #: (Symbol | String)?
      # Vertical alignment mode (:superscript, :subscript, :baseline).
      attr_reader :vertical_align #: (Symbol | String)?
      # Character set numeric identifier (e.g. 128 for Shift JIS).
      attr_reader :charset #: Integer?

      #: (?name: String?, ?size: (Integer | Float | String)?, ?bold: bool?, ?italic: bool?, ?underline: (Symbol | String | bool)?, ?strike: bool?, ?color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?family: Integer?, ?scheme: (Symbol | String)?, ?outline: bool?, ?shadow: bool?, ?condense: bool?, ?extend: bool?, ?vertical_align: (Symbol | String)?, ?charset: Integer?) -> void
      def initialize(name: nil, size: nil, bold: nil, italic: nil, underline: nil, strike: nil, color: nil, family: nil, scheme: nil, outline: nil, shadow: nil, condense: nil, extend: nil, vertical_align: nil, charset: nil)
        @name = name
        @size = size
        @bold = bold
        @italic = italic
        @underline = case underline
                     when true then :single
                     when false then nil
                     else Enums.from_xml(:underline, underline)
                     end
        @strike = strike
        @color = Color.normalize(color)
        @family = family
        @scheme = Enums.from_xml(:font_scheme, scheme)
        @outline = outline
        @shadow = shadow
        @condense = condense
        @extend = extend
        @vertical_align = Enums.from_xml(:vertical_align_run, vertical_align)
        @charset = charset
        freeze
      end

      # Returns a copy with the given attributes replaced. A new name takes away the scheme, the family, and the
      # charset that are not given beside it: they tell of the old name, and Excel shows the font of a scheme in place
      # of the name.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Font]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        return super unless changes.key?(:name) && changes[:name] != name

        super(family: nil, charset: nil, scheme: nil, **changes)
      end

      # Returns whether the font is bold.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def bold?
        @bold ? true : false
      end

      # Returns whether the font is italic.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def italic?
        @italic ? true : false
      end

      # Returns whether the font has strikethrough.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def strike?
        @strike ? true : false
      end

      # Returns whether the font has outline effect.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        @outline ? true : false
      end

      # Returns whether the font has shadow effect.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shadow?
        @shadow ? true : false
      end

      # Returns whether the font is condensed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def condense?
        @condense ? true : false
      end

      # Returns whether the font is extended.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def extend?
        @extend ? true : false
      end
    end

    # One stop of a gradient fill (<stop>): a position along the gradient and the color there.
    #
    # @example
    #   stop = Elements::GradientStop.new(position: 0.5, color: "FF0000")
    #   stop.color #=> #<Xlsxrb::Elements::Color rgb="FFFF0000", ...>
    #
    # @api public
    class GradientStop
      include MetadataRecord

      value_attributes :position, :color

      # Position along the gradient, from 0.0 to 1.0.
      attr_reader :position #: Float?
      # Color at the position, or nil.
      attr_reader :color #: Elements::Color?

      # @param position [Numeric, nil] Position along the gradient, from 0 to 1; kept as a Float.
      # @param color [Elements::Color, Hash, String, Symbol, nil] Color at the position.
      # @raise [ArgumentError] If +color+ is not a color.
      #: (?position: Numeric?, ?color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?) -> void
      def initialize(position: nil, color: nil)
        @position = MetadataRecord.float(position)
        @color = Color.normalize(color)
        freeze
      end
    end

    # Gradient of a fill (<gradientFill>): its kind, its direction or bounds, and its stops.
    #
    # The gradient of a cell and the one of a shape or a chart ({DrawingGradient}) have the names and the units of
    # their own elements. This one has its direction as +degree+ and the positions of its stops from 0 to 1; the
    # other has +angle+ and positions from 0 to 100, in percent. The Hash of one does not make the other.
    #
    # @example
    #   gradient = Elements::GradientFill.new(type: :linear, degree: 90, stops: [{ position: 0, color: "FFFFFF" }, { position: 1, color: "4F81BD" }])
    #   gradient.degree        #=> 90.0
    #   gradient.stops.size    #=> 2
    #
    # @api public
    class GradientFill
      include MetadataRecord

      value_attributes :type, :degree, :left, :right, :top, :bottom, :stops

      # Kind of gradient (`:linear` or `:path`), or nil.
      attr_reader :type #: (Symbol | String)?
      # Angle of a linear gradient in degrees, or nil.
      attr_reader :degree #: Float?
      # Left bound of the inner rectangle of a path gradient, from 0.0 to 1.0, or nil.
      attr_reader :left #: Float?
      # Right bound of the inner rectangle of a path gradient, or nil.
      attr_reader :right #: Float?
      # Top bound of the inner rectangle of a path gradient, or nil.
      attr_reader :top #: Float?
      # Bottom bound of the inner rectangle of a path gradient, or nil.
      attr_reader :bottom #: Float?
      # Stops of the gradient, in the order the file has them; empty without stops.
      attr_reader :stops #: Array[Elements::GradientStop]

      # @param type [Symbol, String, nil] Kind of gradient; an OOXML name such as "linear" becomes its Symbol.
      # @param degree [Numeric, nil] Angle of a linear gradient in degrees; kept as a Float.
      # @param left [Numeric, nil] Left bound of a path gradient; kept as a Float.
      # @param right [Numeric, nil] Right bound of a path gradient; kept as a Float.
      # @param top [Numeric, nil] Top bound of a path gradient; kept as a Float.
      # @param bottom [Numeric, nil] Bottom bound of a path gradient; kept as a Float.
      # @param stops [Array<Elements::GradientStop, Hash>, nil] Stops: each an {Elements::GradientStop}, or a Hash of its
      #   keywords (+{ position: 0, color: "FFFFFF" }+).
      # @raise [ArgumentError] If +stops+ is not an Array of these, or a Hash has an unknown key.
      #: (?type: (Symbol | String)?, ?degree: Numeric?, ?left: Numeric?, ?right: Numeric?, ?top: Numeric?, ?bottom: Numeric?, ?stops: Array[Elements::GradientStop | Hash[Symbol, untyped]]?) -> void
      def initialize(type: nil, degree: nil, left: nil, right: nil, top: nil, bottom: nil, stops: nil)
        @type = Enums.from_xml(:gradient_type, type)
        @degree = MetadataRecord.float(degree)
        @left = MetadataRecord.float(left)
        @right = MetadataRecord.float(right)
        @top = MetadataRecord.float(top)
        @bottom = MetadataRecord.float(bottom)
        @stops = MetadataRecord.parts(GradientStop, :stops, stops) || EMPTY_ARRAY
        freeze
      end
    end

    # Fill style definition in stylesheet (<fill>).
    #
    # +gradient+ describes a <gradientFill> in place of a pattern: an {Elements::GradientFill}, or a
    # Hash of its keywords, { type:, degree:, left:, right:, top:, bottom:, stops: [{ position:, color: }] }.
    # @api public
    class Fill
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { pattern: :pattern_type }.freeze
      private_constant :KEY_ALIASES

      REMOVED_KEYWORDS = { fg_color: "use :foreground_color", bg_color: "use :background_color" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :pattern_type, :foreground_color, :background_color, :gradient

      # Fill pattern type (:solid, :gray125, :none, etc.).
      attr_reader :pattern_type #: (Symbol | String)?
      # Gradient that the fill has in place of a pattern, or nil.
      attr_reader :gradient #: Elements::GradientFill?

      #: (?pattern_type: (Symbol | String)?, ?foreground_color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?background_color: (Elements::Color | Hash[Symbol, untyped] | String | Symbol)?, ?gradient: (Elements::GradientFill | Hash[Symbol, untyped])?) -> void
      def initialize(pattern_type: nil, foreground_color: nil, background_color: nil, gradient: nil)
        @pattern_type = Enums.from_xml(:pattern_type, pattern_type)
        @foreground_color = Color.normalize(foreground_color)
        @background_color = Color.normalize(background_color)
        @gradient = MetadataRecord.part(GradientFill, :gradient, gradient)
        freeze
      end

      # The attributes of a pattern.
      PATTERN_ATTRIBUTES = %i[pattern_type foreground_color background_color].freeze
      private_constant :PATTERN_ATTRIBUTES

      # Returns a copy with the given attributes replaced. A pattern or its color takes away a gradient, and a gradient
      # takes away a pattern, as a fill has one of them.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Fill]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        pattern = PATTERN_ATTRIBUTES.any? { |name| changes[name] }
        if changes[:gradient] then pattern ? super : super(pattern_type: nil, foreground_color: nil, background_color: nil, **changes)
        elsif pattern then super(gradient: nil, **changes)
        else super
        end
      end

      # Returns the foreground color of the pattern (<fgColor>), or nil.
      attr_reader :foreground_color #: Elements::Color?

      # Returns the background color of the pattern (<bgColor>), or nil.
      attr_reader :background_color #: Elements::Color?
    end

    # One side of a border in the stylesheet (<left>, <right>, <top>, <bottom>, <diagonal>,
    # <start>, <end>, <vertical>, or <horizontal>): a line style and a color.
    #
    # @example
    #   side = Elements::BorderSide.new(style: :thin, color: "FF0000")
    #   side.style #=> :thin
    #   side.color #=> #<Xlsxrb::Elements::Color rgb="FFFF0000" ...>
    #
    # @api public
    class BorderSide
      include MetadataRecord

      value_attributes :style, :color

      # Line style (`:thin`, `:medium`, `:dashed`, `:double`, etc.), or nil.
      attr_reader :style #: (Symbol | String | Integer)?
      # Line color, or nil.
      attr_reader :color #: Elements::Color?

      # Returns +side+ as a BorderSide: nil and a BorderSide as they are, and a Hash of the
      # keywords of {#initialize} as a new BorderSide.
      #
      # @api private
      # @param name [Symbol] The attribute that holds the side, for the error message.
      # @param side [Elements::BorderSide, Hash, nil]
      # @return [Elements::BorderSide, nil]
      # @raise [ArgumentError] If +side+ is none of these, or the Hash has an unknown key.
      #: (Symbol name, untyped side) -> Elements::BorderSide?
      def self.normalize(name, side)
        case side
        when nil, BorderSide then side
        when Hash then new(**side)
        else raise ArgumentError, "#{name} must be an Elements::BorderSide, a Hash, or nil (got #{side.inspect})"
        end
      end

      # @param style [Symbol, String, nil] Line style, such as :medium_dashed.
      # @param color [Elements::Color, String, Symbol, Hash, nil] Line color in any form {Elements::Color.normalize} takes.
      #: (?style: (Symbol | String | Integer)?, ?color: (Elements::Color | String | Symbol | Hash[Symbol, untyped])?) -> void
      def initialize(style: nil, color: nil)
        @style = Enums.from_xml(:border_style, style)
        @color = Color.normalize(color)
        freeze
      end
    end

    # Border style definition in stylesheet (<border>).
    # @api public
    class Border
      include MetadataRecord

      value_attributes :left, :right, :top, :bottom, :diagonal, :diagonal_up, :diagonal_down, :start, :end, :vertical, :horizontal, :outline

      # Left side.
      attr_reader :left #: Elements::BorderSide?
      # Right side.
      attr_reader :right #: Elements::BorderSide?
      # Top side.
      attr_reader :top #: Elements::BorderSide?
      # Bottom side.
      attr_reader :bottom #: Elements::BorderSide?
      # Diagonal line.
      attr_reader :diagonal #: Elements::BorderSide?
      # Leading side in the reading direction.
      attr_reader :start #: Elements::BorderSide?
      # Trailing side in the reading direction.
      attr_reader :end #: Elements::BorderSide?
      # Inner vertical line of a range.
      attr_reader :vertical #: Elements::BorderSide?
      # Inner horizontal line of a range.
      attr_reader :horizontal #: Elements::BorderSide?

      # Each side is an {Elements::BorderSide}, a Hash of its keywords (+{ style: :thin, color: "FF0000" }+), or nil.
      #
      # @raise [ArgumentError] If a side is something else, or its Hash has an unknown key.
      #: (?left: (Elements::BorderSide | Hash[Symbol, untyped])?, ?right: (Elements::BorderSide | Hash[Symbol, untyped])?, ?top: (Elements::BorderSide | Hash[Symbol, untyped])?, ?bottom: (Elements::BorderSide | Hash[Symbol, untyped])?, ?diagonal: (Elements::BorderSide | Hash[Symbol, untyped])?, ?diagonal_up: bool?, ?diagonal_down: bool?, ?start: (Elements::BorderSide | Hash[Symbol, untyped])?, ?end: (Elements::BorderSide | Hash[Symbol, untyped])?, ?vertical: (Elements::BorderSide | Hash[Symbol, untyped])?, ?horizontal: (Elements::BorderSide | Hash[Symbol, untyped])?, ?outline: bool?) -> void
      def initialize(left: nil, right: nil, top: nil, bottom: nil, diagonal: nil, diagonal_up: nil, diagonal_down: nil, start: nil, end: nil, vertical: nil, horizontal: nil, outline: nil)
        @left = BorderSide.normalize(:left, left)
        @right = BorderSide.normalize(:right, right)
        @top = BorderSide.normalize(:top, top)
        @bottom = BorderSide.normalize(:bottom, bottom)
        @diagonal = BorderSide.normalize(:diagonal, diagonal)
        @diagonal_up = diagonal_up
        @diagonal_down = diagonal_down
        @start = BorderSide.normalize(:start, start)
        @end = BorderSide.normalize(:end, binding.local_variable_get(:end))
        @vertical = BorderSide.normalize(:vertical, vertical)
        @horizontal = BorderSide.normalize(:horizontal, horizontal)
        @outline = outline
        freeze
      end

      # Returns whether diagonal up border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def diagonal_up?
        @diagonal_up ? true : false
      end

      # Returns whether diagonal down border is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def diagonal_down?
        @diagonal_down ? true : false
      end

      # Returns whether outline borders are enabled (defaults to true per ECMA-376).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def outline?
        @outline.nil? || @outline ? true : false
      end
    end

    # Alignment style definition in stylesheet (<alignment>).
    # @api public
    class Alignment
      include MetadataRecord

      value_attributes(
        :horizontal, :vertical, :wrap_text, :text_rotation, :indent,
        :relative_indent, :shrink_to_fit, :reading_order, :justify_last_line
      )

      # Horizontal alignment (`left`, `center`, `right`, `fill`, `justify`, etc.).
      attr_reader :horizontal #: (String | Symbol)?
      # Vertical alignment (`top`, `center`, `bottom`, `justify`, `distributed`).
      attr_reader :vertical #: (String | Symbol)?
      # Text rotation in degrees: 1 to 90 turns the text up, -90 to -1 turns it down, and 255 stacks its letters.
      attr_reader :text_rotation #: Numeric?
      # Horizontal indentation level count.
      attr_reader :indent #: Integer?
      # Additional indentation delta in differential formats.
      attr_reader :relative_indent #: Integer?
      # Reading order (`0` context, `1` left-to-right, `2` right-to-left).
      attr_reader :reading_order #: Integer?

      #: (?horizontal: (String | Symbol)?, ?vertical: (String | Symbol)?, ?wrap_text: bool?, ?text_rotation: Numeric?, ?indent: Integer?, ?relative_indent: Integer?, ?shrink_to_fit: bool?, ?reading_order: Integer?, ?justify_last_line: bool?) -> void
      def initialize(horizontal: nil, vertical: nil, wrap_text: nil, text_rotation: nil, indent: nil, relative_indent: nil, shrink_to_fit: nil, reading_order: nil, justify_last_line: nil)
        @horizontal = Enums.from_xml(:horizontal_alignment, horizontal)
        @vertical = Enums.from_xml(:vertical_alignment, vertical)
        @wrap_text = wrap_text
        @text_rotation = DslHelpers.text_degrees(text_rotation)
        @indent = indent
        @relative_indent = relative_indent
        @shrink_to_fit = shrink_to_fit
        @reading_order = reading_order
        @justify_last_line = justify_last_line
        freeze
      end

      # Returns whether text wrapping is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def wrap_text?
        @wrap_text ? true : false
      end

      # Returns whether shrink to fit is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def shrink_to_fit?
        @shrink_to_fit ? true : false
      end

      # Returns whether justify last line is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def justify_last_line?
        @justify_last_line ? true : false
      end
    end

    # Cell protection style definition in stylesheet (<protection>, CT_CellProtection).
    # @api public
    class CellProtection
      include MetadataRecord

      value_attributes :locked, :hidden

      #: (?locked: bool?, ?hidden: bool?) -> void
      def initialize(locked: nil, hidden: nil)
        @locked = locked
        @hidden = hidden
        freeze
      end

      # Returns whether the cell is locked (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locked?
        @locked.nil? || @locked ? true : false
      end

      # Returns whether the cell formula is hidden.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end
    end

    # Cell format record in stylesheet (<xf> in <cellXfs> or <cellStyleXfs>).
    # @api public
    class CellFormat
      include MetadataRecord

      REMOVED_KEYWORDS = { num_fmt_id: "use :number_format_id", xf_id: "use :cell_style_format_id" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :number_format_id, :font_id, :fill_id, :border_id, :cell_style_format_id,
        :apply_number_format, :apply_font, :apply_fill, :apply_border,
        :apply_alignment, :apply_protection, :alignment, :protection,
        :quote_prefix, :pivot_button
      )

      # Zero-based font index (`fontId`).
      attr_reader :font_id #: Integer?
      # Zero-based fill index (`fillId`).
      attr_reader :fill_id #: Integer?
      # Zero-based border index (`borderId`).
      attr_reader :border_id #: Integer?
      # Cell alignment configuration, or nil.
      attr_reader :alignment #: Elements::Alignment?
      # Cell protection configuration, or nil.
      attr_reader :protection #: Elements::CellProtection?

      #: (?number_format_id: Integer?, ?font_id: Integer?, ?fill_id: Integer?, ?border_id: Integer?, ?cell_style_format_id: Integer?, ?apply_number_format: bool?, ?apply_font: bool?, ?apply_fill: bool?, ?apply_border: bool?, ?apply_alignment: bool?, ?apply_protection: bool?, ?alignment: (Elements::Alignment | Hash[Symbol, untyped])?, ?protection: (Elements::CellProtection | Hash[Symbol, untyped])?, ?quote_prefix: bool?, ?pivot_button: bool?) -> void
      def initialize(
        number_format_id: nil, font_id: nil, fill_id: nil, border_id: nil, cell_style_format_id: nil,
        apply_number_format: nil, apply_font: nil, apply_fill: nil, apply_border: nil,
        apply_alignment: nil, apply_protection: nil, alignment: nil, protection: nil,
        quote_prefix: nil, pivot_button: nil
      )
        @number_format_id = number_format_id
        @font_id = font_id
        @fill_id = fill_id
        @border_id = border_id
        @cell_style_format_id = cell_style_format_id
        @apply_number_format = apply_number_format
        @apply_font = apply_font
        @apply_fill = apply_fill
        @apply_border = apply_border
        @apply_alignment = apply_alignment
        @apply_protection = apply_protection
        @alignment = case alignment
                     when Hash then Alignment.new(**alignment)
                     else alignment
                     end
        @protection = case protection
                      when Hash then CellProtection.new(**protection)
                      else protection
                      end
        @quote_prefix = quote_prefix
        @pivot_button = pivot_button
        freeze
      end

      # Returns the index of the cell style format that the format is based on (`xfId`), or nil.
      attr_reader :cell_style_format_id #: Integer?

      # Returns the id of the number format (`numFmtId`), or nil.
      attr_reader :number_format_id #: Integer?

      # Returns whether quote prefix is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def quote_prefix?
        @quote_prefix ? true : false
      end

      # Returns whether pivot button is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot_button?
        @pivot_button ? true : false
      end

      # Returns whether number format is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_number_format?
        @apply_number_format ? true : false
      end

      # Returns whether font is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_font?
        @apply_font ? true : false
      end

      # Returns whether fill is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_fill?
        @apply_fill ? true : false
      end

      # Returns whether border is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_border?
        @apply_border ? true : false
      end

      # Returns whether alignment is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_alignment?
        @apply_alignment ? true : false
      end

      # Returns whether protection is applied.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def apply_protection?
        @apply_protection ? true : false
      end
    end

    # Part of an image that is shown (<a:srcRect>): how much of each side is cropped, as a
    # share of the width or height of the image. {Image#source_rect} gives the sides in percent.
    #
    # @example
    #   rect = Elements::SourceRect.new(top: 10, left: 5)
    #   rect.top #=> 10
    #
    # @api public
    class SourceRect
      include MetadataRecord

      value_attributes :top, :bottom, :left, :right

      # Crop from the top edge (`t`), or nil.
      attr_reader :top #: (Integer | Float)?
      # Crop from the bottom edge (`b`), or nil.
      attr_reader :bottom #: (Integer | Float)?
      # Crop from the left edge (`l`), or nil.
      attr_reader :left #: (Integer | Float)?
      # Crop from the right edge (`r`), or nil.
      attr_reader :right #: (Integer | Float)?

      # @param top [Integer, Float, nil] Crop from the top edge.
      # @param bottom [Integer, Float, nil] Crop from the bottom edge.
      # @param left [Integer, Float, nil] Crop from the left edge.
      # @param right [Integer, Float, nil] Crop from the right edge.
      #: (?top: (Integer | Float)?, ?bottom: (Integer | Float)?, ?left: (Integer | Float)?, ?right: (Integer | Float)?) -> void
      def initialize(top: nil, bottom: nil, left: nil, right: nil)
        @top = top
        @bottom = bottom
        @left = left
        @right = right
        freeze
      end
    end

    # Number format of a differential format (<numFmt> in <dxf>): an id and a format code.
    #
    # @example
    #   format = Elements::NumberFormat.new(number_format_id: 164, format_code: "0.00")
    #   format.format_code #=> "0.00"
    #
    # @api public
    class NumberFormat
      include MetadataRecord

      REMOVED_KEYWORDS = { num_fmt_id: "use :number_format_id" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :number_format_id, :format_code

      # Number format code (`formatCode`), or nil.
      attr_reader :format_code #: String?

      # @param number_format_id [Integer, nil] Number format id; 164 and above for a custom format.
      # @param format_code [String, nil] Number format code, such as "0.00".
      #
      #: (?number_format_id: Integer?, ?format_code: String?) -> void
      def initialize(number_format_id: nil, format_code: nil)
        @number_format_id = number_format_id
        @format_code = format_code
        freeze
      end

      # Returns the number format id (`numFmtId`), or nil.
      attr_reader :number_format_id #: Integer?
    end

    # Differential format in stylesheet (<dxf> in <dxfs>).
    # @api public
    class DifferentialFormat
      include MetadataRecord

      value_attributes :font, :fill, :border, :number_format, :alignment, :protection

      # Differential font override, or nil.
      attr_reader :font #: Elements::Font?
      # Differential fill override, or nil.
      attr_reader :fill #: Elements::Fill?
      # Differential border override, or nil.
      attr_reader :border #: Elements::Border?
      # Differential number format, or nil.
      attr_reader :number_format #: Elements::NumberFormat?
      # Differential alignment override, or nil.
      attr_reader :alignment #: Elements::Alignment?
      # Differential protection override, or nil.
      attr_reader :protection #: Elements::CellProtection?

      # @param font [Elements::Font, Hash, nil] Differential font.
      # @param fill [Elements::Fill, Hash, nil] Differential fill.
      # @param border [Elements::Border, Hash, nil] Differential border.
      # @param number_format [Elements::NumberFormat, Hash, nil] Differential number format: an
      #   {Elements::NumberFormat}, or a Hash of its keywords (+{ number_format_id: 164, format_code: "0.00" }+).
      # @param alignment [Elements::Alignment, Hash, nil] Differential alignment.
      # @param protection [Elements::CellProtection, Hash, nil] Differential protection.
      # @raise [ArgumentError] If +number_format+ is none of these, or the Hash has an unknown key.
      #: (?font: (Elements::Font | Hash[Symbol, untyped])?, ?fill: (Elements::Fill | Hash[Symbol, untyped])?, ?border: (Elements::Border | Hash[Symbol, untyped])?, ?number_format: (Elements::NumberFormat | Hash[Symbol, untyped])?, ?alignment: (Elements::Alignment | Hash[Symbol, untyped])?, ?protection: (Elements::CellProtection | Hash[Symbol, untyped])?) -> void
      def initialize(font: nil, fill: nil, border: nil, number_format: nil, alignment: nil, protection: nil)
        @font = case font
                when Hash then Font.new(**font)
                else font
                end
        @fill = case fill
                when Hash then Fill.new(**fill)
                else fill
                end
        @border = case border
                  when Hash then Border.new(**border)
                  else border
                  end
        @number_format = MetadataRecord.part(NumberFormat, :number_format, number_format)
        @alignment = case alignment
                     when Hash then Alignment.new(**alignment)
                     else alignment
                     end
        @protection = case protection
                      when Hash then CellProtection.new(**protection)
                      else protection
                      end
        freeze
      end
    end

    # Named cell style in stylesheet (<cellStyle> in <cellStyles>).
    # @api public
    class CellStyle
      include MetadataRecord

      REMOVED_KEYWORDS = { i_level: "use :outline_level", xf_id: "use :cell_style_format_id" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :name, :cell_style_format_id, :builtin_id, :outline_level, :hidden, :custom_builtin

      # Named cell style title (e.g. "Normal").
      attr_reader :name #: String?
      # Built-in style index (`builtinId`).
      attr_reader :builtin_id #: Integer?

      #: (?name: String?, ?cell_style_format_id: Integer?, ?builtin_id: Integer?, ?outline_level: Integer?, ?hidden: bool?, ?custom_builtin: bool?) -> void
      def initialize(name: nil, cell_style_format_id: nil, builtin_id: nil, outline_level: nil, hidden: nil, custom_builtin: nil)
        @name = name
        @cell_style_format_id = cell_style_format_id
        @builtin_id = builtin_id
        @outline_level = outline_level
        @hidden = hidden
        @custom_builtin = custom_builtin
        freeze
      end

      # Returns the index of the cell style format of the style (`xfId`), or nil.
      attr_reader :cell_style_format_id #: Integer?

      # Returns the outline level that the style is for (`iLevel`), or nil.
      attr_reader :outline_level #: Integer?

      # Returns whether the cell style is hidden from Excel's style gallery UI.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end

      # Returns whether this built-in cell style definition has been customized.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def custom_builtin?
        @custom_builtin ? true : false
      end
    end

    # Color definition in stylesheet (<color>, CT_Color).
    # @api public
    class Color
      include MetadataRecord

      value_attributes :rgb, :indexed, :theme, :tint, :auto

      # Uppercase 8-digit ARGB hex string (e.g. "FFFF0000"), or nil.
      attr_reader :rgb #: String?
      # Indexed color table entry.
      attr_reader :indexed #: Integer?
      # Theme color slot index.
      attr_reader :theme #: Integer?
      # Color tint adjustment (-1.0..1.0).
      attr_reader :tint #: Float?

      #: (?rgb: (String | Symbol)?, ?indexed: Integer?, ?theme: Integer?, ?tint: Numeric?, ?auto: bool?) -> void
      def initialize(rgb: nil, indexed: nil, theme: nil, tint: nil, auto: nil)
        @rgb = self.class.normalize_rgb(rgb)
        raise ArgumentError, "invalid color indexed value: #{indexed.inspect} (expected non-negative Integer)" unless self.class.valid_index?(indexed)
        raise ArgumentError, "invalid color theme value: #{theme.inspect} (expected non-negative Integer)" unless self.class.valid_index?(theme)
        # A Range of Integers covers a Float inside it, and no NaN, no infinity, and nothing that is not
        # Numeric. A Range of Floats raises for NaN from Ruby 4.1.
        raise ArgumentError, "invalid color tint value: #{tint.inspect} (expected Numeric in -1.0..1.0)" unless tint.nil? || (-1..1).cover?(tint)
        raise ArgumentError, "invalid color auto value: #{auto.inspect} (expected true, false, or nil)" unless [nil, true, false].include?(auto)

        @indexed = indexed
        @theme = theme
        @tint = tint&.to_f
        @auto = auto
        freeze
      end

      # What a color is given by, one of them for each color.
      KINDS = %i[rgb indexed theme auto].freeze
      private_constant :KINDS

      # Returns a copy with the given attributes replaced. A color given another way takes away what gave the old one,
      # with its tint, as Excel shows the theme color of a color that has an RGB value too.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Color]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        given = KINDS.select { |kind| changes[kind] }
        return super if given.empty?

        held = to_h
        left = given.all? { |kind| held[kind] } ? KINDS : [*KINDS, :tint]
        super(**(left - given).to_h { |name| [name, nil] }, **changes)
      end

      # Returns whether automatic color is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def auto?
        @auto ? true : false
      end

      # Returns whether +value+ can be an indexed or theme color number: nil or a non-negative Integer.
      #
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (untyped value) -> bool?
      def self.valid_index?(value)
        Deprecation.warn_internal("Elements::Color.valid_index?")

        case value
        when nil then true
        when Integer then value >= 0
        end
      end

      # Normalizes any supported SpreadsheetML color input to an {Elements::Color}, or returns nil.
      # Raises ArgumentError for unrecognized inputs per ADR 0032.
      #
      # @param spec [Elements::Color, String, Symbol, Hash, nil]
      # @return [Elements::Color, nil]
      # @api private
      #: (untyped spec) -> Elements::Color?
      def self.normalize(spec)
        case spec
        when nil, Color
          spec
        when Symbol, String
          new(rgb: spec)
        when Hash
          raise ArgumentError, "invalid color: {} (empty color hash)" if spec.empty?

          normalized = StrictKeywords.normalize(self, spec)
          new(**normalized)
        else
          raise ArgumentError, "invalid color: #{spec.inspect}"
        end
      end

      # Normalizes a hex String or named color Symbol to uppercase 8-character AARRGGBB.
      #
      # @param rgb [String, Symbol, nil]
      # @return [String, nil]
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (untyped rgb) -> String?
      def self.normalize_rgb(rgb)
        Deprecation.warn_internal("Elements::Color.normalize_rgb")

        case rgb
        when nil
          nil
        when Symbol
          StyleBuilder.named_color_rgb(rgb) || raise(ArgumentError, "invalid color: #{rgb.inspect}")
        when /\A#\h{3}\z/
          "FF#{rgb.delete_prefix("#").gsub(/./, '\0\0').upcase}"
        when /\A#?\h{6}\z/
          "FF#{rgb.delete_prefix("#").upcase}"
        when /\A#?\h{8}\z/
          rgb.delete_prefix("#").upcase
        else
          raise ArgumentError, "invalid color rgb: #{rgb.inspect}"
        end
      end

      # Folds legacy flat listener tab_color_* keys into a single :tab_color Elements::Color entry.
      #
      # @param props [Hash]
      # @return [Hash]
      # @api private
      #: (Hash[Symbol, untyped] props) -> Hash[Symbol, untyped]
      def self.fold_tab_color(props)
        return props unless props.key?(:tab_color_theme) || props.key?(:tab_color_tint) || props.key?(:tab_color_indexed) || props.key?(:tab_color_auto)

        folded = props.dup
        theme = folded.delete(:tab_color_theme)
        tint = folded.delete(:tab_color_tint)
        indexed = folded.delete(:tab_color_indexed)
        auto = folded.delete(:tab_color_auto)
        given = folded[:tab_color]
        folded[:tab_color] = if given.nil?
                               new(theme: theme, indexed: (indexed unless theme), auto: (true if auto && !theme && !indexed), tint: tint) if theme || indexed || auto
                             elsif tint && !given.is_a?(Color)
                               new(rgb: given, tint: tint)
                             else
                               given
                             end
        folded
      end
    end
  end
end
