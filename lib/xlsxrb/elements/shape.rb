# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Drawing shape entry (<xdr:sp>).
    # @api public
    class Shape
      include MetadataRecord

      OPTIONS_OF = :shape
      private_constant :OPTIONS_OF
      singleton_class.prepend(OptionKeywords)
      include OptionKeywords::With

      REMOVED_KEYWORDS = {
        anchor: "use :from_column, :from_row, :to_column, :to_row",
        from: "use :from_column, :from_row",
        to: "use :to_column, :to_row"
      }.freeze

      value_attributes(
        :id, :name, :type, :text, :preset, :width, :height, :left, :top,
        :from_column, :from_row, :to_column, :to_row,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset, :width_emu, :height_emu,
        :options,
        open_keywords: true
      )

      # Drawing shape identifier.
      attr_reader :id #: Integer?
      # Shape name.
      attr_reader :name #: String?
      # Shape element type (`sp`, `cxnSp`, etc.).
      attr_reader :type #: String?
      # Text content inside the shape.
      attr_reader :text #: String?
      # Preset geometry (:rect, :round_rect, :ellipse, etc.).
      attr_reader :preset #: (Symbol | String)?
      # Extent width in EMUs or points.
      attr_reader :width #: (Float | Integer)?
      # Extent height in EMUs or points.
      attr_reader :height #: (Float | Integer)?
      # Absolute left offset.
      attr_reader :left #: (Float | Integer)?
      # Absolute top offset.
      attr_reader :top #: (Float | Integer)?
      # 0-based starting column index.
      attr_reader :from_column #: Integer?
      # 0-based starting row index.
      attr_reader :from_row #: Integer?
      # 0-based ending column index.
      attr_reader :to_column #: Integer?
      # 0-based ending row index.
      attr_reader :to_row #: Integer?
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

      #: (?id: Integer?, ?name: String?, ?type: String?, ?text: String?, ?preset: (Symbol | String)?, ?width: (Float | Integer)?, ?height: (Float | Integer)?, ?left: (Float | Integer)?, ?top: (Float | Integer)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, ?from_column_offset: Numeric?, ?from_row_offset: Numeric?, ?to_column_offset: Numeric?, ?to_row_offset: Numeric?, ?width_emu: Integer?, ?height_emu: Integer?, **untyped) -> void
      def initialize(id: nil, name: nil, type: nil, text: nil, preset: nil, width: nil, height: nil, left: nil, top: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, **given)
        opts = DslHelpers.held_shape_keywords(given, "Elements::Shape")
        opts = opts.merge(edit_as: Enums.from_xml(:edit_as, opts[:edit_as])) if opts[:edit_as]
        opts = opts.merge(rotation: MetadataRecord.float(opts[:rotation])) if opts[:rotation]
        # A new preset takes the place of the outline that was read.
        opts = opts.except(:custom_geometry) if preset
        DslHelpers.custom_geometry!(opts[:custom_geometry])
        @id = id
        @name = name
        @type = type
        text = text.to_s if text.is_a?(Numeric)
        @text = DslHelpers.shape_text(given, opts, text)
        @preset = Enums.from_xml(:shape_preset, preset)
        @width = width
        @height = height
        @left = left
        @top = top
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
        @options = (opts unless opts.empty?)
        freeze
      end

      # Returns the outline of the shape, or nil for a shape that holds none.
      #
      # @return [Elements::DrawingLine, nil]
      # @api public
      #: () -> Elements::DrawingLine?
      def line
        held = @options || EMPTY_HASH
        DrawingLine.from_ooxml(
          none: held[:no_line], color: held[:line_color], alpha: held[:line_alpha], transforms: held[:line_color_transforms],
          width: held[:line_width], dash: held[:line_dash], custom_dash: held[:line_custom_dash], cap: held[:line_cap],
          compound: held[:line_compound], alignment: held[:line_align], join: held[:line_join],
          miter_limit: held[:line_miter_limit], head_end: held[:head_end], tail_end: held[:tail_end]
        )
      end

      # Returns the fill of the shape, or nil for a shape that holds none.
      #
      # @return [Elements::DrawingFill, nil]
      # @api public
      #: () -> Elements::DrawingFill?
      def fill
        held = @options || EMPTY_HASH
        DrawingFill.from_ooxml(
          none: held[:no_fill], color: held[:fill_color], alpha: held[:fill_alpha], transforms: held[:fill_color_transforms],
          gradient: held[:gradient_fill], pattern: held[:pattern_fill]
        )
      end

      # Returns the effects of the shape, or nil for a shape that holds none.
      #
      # @example
      #   shape = Elements::Shape.new(effects: { outer_shadow: { blur_radius: 4, color: "000000" } })
      #   shape.effects.outer_shadow.blur_radius #=> 4.0
      #
      # @return [Elements::DrawingEffects, nil]
      # @api public
      #: () -> Elements::DrawingEffects?
      def effects
        nested(DrawingEffects, :effects)
      end

      # Returns the properties of the text body of the shape, or nil for a shape that holds no
      # text or none of them.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", text_body: { insets: { left: 7.2 } })
      #   shape.text_body.insets.left #=> 7.2
      #
      # @return [Elements::DrawingTextBody, nil]
      # @api public
      #: () -> Elements::DrawingTextBody?
      def text_body
        nested(DrawingTextBody, :text_body) unless paragraphs.nil?
      end

      # Returns the paragraphs of the text of the shape, one for a text given with +text:+, or
      # nil for a shape without a text. The runs of a text of one paragraph are not read from a
      # file: such a paragraph has the whole text and one font.
      #
      # @example
      #   shape = Elements::Shape.new(paragraphs: [{ runs: [{ text: "plain " }, { text: "bold", font: { bold: true } }] }])
      #   shape.paragraphs[0].runs[1].font.bold? #=> true
      #
      # @return [Array<Elements::DrawingTextParagraph>, nil]
      # @api public
      #: () -> Array[Elements::DrawingTextParagraph]?
      def paragraphs
        entries = DslHelpers.nested_shape_paragraphs(@text, @options || EMPTY_HASH)
        entries.map { |entry| DrawingTextParagraph.new(**entry) }.freeze unless entries.empty?
      end

      # Returns the properties of the paragraph of a text of one paragraph, or nil when it
      # holds none. A text of several paragraphs has them in {#paragraphs}.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", paragraph: { alignment: :center })
      #   shape.paragraph.alignment #=> :center
      #
      # @return [Elements::DrawingParagraph, nil]
      # @api public
      #: () -> Elements::DrawingParagraph?
      def paragraph
        only_paragraph&.paragraph
      end

      # Returns the font of a text of one paragraph, or nil when it holds none. A text of
      # several paragraphs has the fonts in {#paragraphs}.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", font: { size: 10.5 })
      #   shape.font.size #=> 10.5
      #
      # @return [Elements::DrawingFont, nil]
      # @api public
      #: () -> Elements::DrawingFont?
      def font
        only_paragraph&.font
      end

      # Returns the font of the end of the paragraph of a text of one paragraph, or nil when it
      # holds none. A text of several paragraphs has the fonts in {#paragraphs}.
      #
      # @return [Elements::DrawingFont, nil]
      # @api public
      #: () -> Elements::DrawingFont?
      def end_paragraph_font
        only_paragraph&.end_paragraph_font
      end

      # Returns the reference to the cell whose value the shape shows as its text, or nil.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def text_link
        nested_value(:text_link)
      end

      # Returns whether the text of the shape is locked when the sheet is protected. true when the shape does not say
      # so, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_text?
        nested_value(:locks_text) != false
      end

      # Returns whether the shape cannot be grouped with others.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_group?
        nested_value(:no_group) ? true : false
      end

      # Returns whether the shape cannot be rotated.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_rotation?
        nested_value(:no_rotation) ? true : false
      end

      # Returns a new shape with the given attributes replaced. A nested keyword, such as
      # +line:+ or +fill:+, replaces everything the shape holds for that part, and nil for one
      # of them clears the part.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Shape]
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (**untyped changes) -> self
      def with(**changes)
        cleared = DslHelpers.replaced_shape_keywords(changes.keys).to_h { |name| [name, nil] }
        held = to_h
        text = DslHelpers.changed_shape_text(changes, held)
        changes = changes.except(:paragraph, :end_paragraph_font) if text[:text_paragraphs]
        super(**cleared, **text, **DslHelpers.resized_drawing(changes, held), **changes)
      end

      private

      #: (Symbol key) -> untyped
      def nested_value(key)
        DslHelpers.nested_shape_keyword(key, @options)
      end

      #: (untyped klass, Symbol key) -> untyped
      def nested(klass, key)
        value = nested_value(key)
        klass.new(**value) if value
      end

      #: () -> Elements::DrawingTextParagraph?
      def only_paragraph
        list = paragraphs || EMPTY_ARRAY
        list.first if list.one?
      end
    end
  end
end
