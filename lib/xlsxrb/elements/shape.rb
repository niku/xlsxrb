# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # A shape of a worksheet, such as a rectangle with a text (<tt><xdr:sp></tt>).
    #
    # Its attributes have the names, the units, and the Symbols of the keywords of
    # {WorksheetBuilder#shape}, which takes the {#to_h} of a shape.
    #
    # @example
    #   shape = Elements::Shape.new(preset: :round_rect, text: "Total", font: { bold: true }, line: { color: "000000", width: 1.5 })
    #   shape.font.bold?       #=> true
    #   shape.line.width       #=> 1.5
    #   shape.to_h.fetch(:line) #=> { color: { rgb: "000000", transforms: [] }, width: 1.5 }
    #
    # @api public
    class Shape
      include MetadataRecord
      include ParagraphName

      OPTIONS_OF = :shape
      # The attributes of a text of one paragraph.
      TEXT_KEYWORDS = %i[text font paragraph_properties end_paragraph_font].freeze
      private_constant :OPTIONS_OF, :TEXT_KEYWORDS
      singleton_class.prepend(OptionKeywords)

      REMOVED_KEYWORDS = {
        **DslHelpers::REMOVED_SHAPE_KEYWORDS.to_h { |old, name| [old, "use #{name}".freeze] },
        anchor: "use :from_column, :from_row, :to_column, :to_row",
        from: "use :from_column, :from_row",
        to: "use :to_column, :to_row",
        width: "use :width_emu", height: "use :height_emu", left: "use :from_column", top: "use :from_row",
        type: "a file has no type of a shape; use :preset for its outline"
      }.freeze
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :id, :name, :text, :preset,
        :from_column, :from_row, :to_column, :to_row,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset, :width_emu, :height_emu,
        :edit_as, :rotation, :description, :title, :hidden, :macro, :published, :locks_with_sheet, :prints_with_sheet,
        :adjust_values, :custom_geometry, :fill, :line, :effects,
        :font, :paragraph_properties, :end_paragraph_font, :paragraphs, :text_body, :text_link, :locks_text, :no_group, :no_rotation, extra_keywords: %i[paragraph]
      )
      value_lists :adjust_values, :paragraphs

      # Drawing shape identifier.
      attr_reader :id #: Integer?
      # Shape name.
      attr_reader :name #: String?
      # Text of the shape, with a line break between its paragraphs, or nil for a shape without a text.
      attr_reader :text #: String?
      # Preset geometry (:rect, :round_rect, :ellipse, etc.).
      attr_reader :preset #: (Symbol | String)?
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
      # How the shape follows its cells (+:two_cell+, +:one_cell+, or +:absolute+), or nil.
      attr_reader :edit_as #: (Symbol | String)?
      # Rotation in degrees, or nil.
      attr_reader :rotation #: Float?
      # Alternative text, or nil.
      attr_reader :description #: String?
      # Title of the alternative text, or nil.
      attr_reader :title #: String?
      # Name of the macro that a click runs, or nil.
      attr_reader :macro #: String?
      # Values that change the outline of the preset.
      attr_reader :adjust_values #: Array[Elements::DrawingAdjustValue]
      # Outline of a freeform shape as a Hash of the element +a:custGeom+, or nil for a shape with a preset.
      attr_reader :custom_geometry #: Hash[Symbol, untyped]?
      # Fill, or nil for a shape that has none of its own.
      attr_reader :fill #: Elements::DrawingFill?
      # Outline, or nil for a shape that has none of its own.
      attr_reader :line #: Elements::DrawingLine?
      # Effects, or nil.
      attr_reader :effects #: Elements::DrawingEffects?
      # Font of a text of one paragraph, or nil when it has none. A text of several paragraphs, or of a
      # paragraph with several runs, has its fonts in {#paragraphs}.
      attr_reader :font #: Elements::DrawingFont?
      # Properties of the paragraph of a text of one paragraph, or nil when it has none. A text of
      # several paragraphs has them in {#paragraphs}.
      attr_reader :paragraph_properties #: Elements::DrawingParagraph?
      # Font of the end of the paragraph of a text of one paragraph, or nil when it has none.
      attr_reader :end_paragraph_font #: Elements::DrawingFont?
      # Paragraphs of the text, one for a text given with +text:+. A shape without a text has none. A
      # paragraph with one run has the text and the font of the run.
      attr_reader :paragraphs #: Array[Elements::DrawingTextParagraph]
      # Properties of the text body, or nil for a shape that has no text or none of them.
      attr_reader :text_body #: Elements::DrawingTextBody?
      # Reference to the cell whose value the shape shows as its text, or nil.
      attr_reader :text_link #: String?

      # @param given [Hash{Symbol => Object}] The attributes. A part of the shape is a value object, a Hash of
      #   its keywords, or nil. +paragraphs:+ takes the place of +text:+, +font:+, +paragraph_properties:+, and
      #   +end_paragraph_font:+. +paragraph:+ is the name of +paragraph_properties:+ before 0.5.1, which warns.
      # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
      #: (?id: Integer?, ?name: String?, ?text: untyped, ?preset: (Symbol | String)?, ?from_column: Integer?, ?from_row: Integer?, ?to_column: Integer?, ?to_row: Integer?, ?from_column_offset: Numeric?, ?from_row_offset: Numeric?, ?to_column_offset: Numeric?, ?to_row_offset: Numeric?, ?width_emu: Integer?, ?height_emu: Integer?, ?edit_as: (Symbol | String)?, ?rotation: Numeric?, ?description: String?, ?title: String?, ?hidden: bool?, ?macro: String?, ?published: bool?, ?locks_with_sheet: bool?, ?prints_with_sheet: bool?, ?adjust_values: Array[Elements::DrawingAdjustValue | Hash[Symbol, untyped]]?, ?custom_geometry: Hash[Symbol, untyped]?, ?fill: untyped, ?line: untyped, ?effects: untyped, ?font: untyped, ?paragraph_properties: untyped, ?end_paragraph_font: untyped, ?paragraphs: Array[untyped]?, ?text_body: untyped, ?text_link: String?, ?locks_text: bool?, ?no_group: bool?, ?no_rotation: bool?, ?paragraph: untyped) -> void
      def initialize(id: nil, name: nil, text: nil, preset: nil, from_column: nil, from_row: nil, to_column: nil, to_row: nil, from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil, width_emu: nil, height_emu: nil, edit_as: nil, rotation: nil, description: nil, title: nil, hidden: nil, macro: nil, published: nil, locks_with_sheet: nil, prints_with_sheet: nil, adjust_values: nil, custom_geometry: nil, fill: nil, line: nil, effects: nil, font: nil, paragraph_properties: nil, end_paragraph_font: nil, paragraphs: nil, text_body: nil, text_link: nil, locks_text: nil, no_group: nil, no_rotation: nil, paragraph: nil)
        paragraph_properties = DslHelpers.paragraph_properties({ paragraph: paragraph, paragraph_properties: paragraph_properties }, self.class.name)[:paragraph_properties] if paragraph
        DslHelpers.custom_geometry!(custom_geometry)
        @id = id
        @name = name
        @preset = Enums.from_xml(:shape_preset, preset)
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
        @edit_as = Enums.from_xml(:edit_as, edit_as)
        @rotation = MetadataRecord.float(rotation)
        @description = description
        @title = title
        @hidden = hidden
        @macro = macro
        @published = published
        @locks_with_sheet = locks_with_sheet
        @prints_with_sheet = prints_with_sheet
        @adjust_values = MetadataRecord.list(DrawingAdjustValue, :adjust_values, adjust_values)
        # A new preset takes the place of the outline that was read.
        @custom_geometry = (custom_geometry unless preset)
        @fill = MetadataRecord.part(DrawingFill, :fill, fill)
        @line = MetadataRecord.part(DrawingLine, :line, line)
        @effects = MetadataRecord.part(DrawingEffects, :effects, effects)
        @text_link = text_link
        @locks_text = locks_text
        @no_group = no_group
        @no_rotation = no_rotation
        @text_body = MetadataRecord.part(DrawingTextBody, :text_body, text_body)
        paragraphs = nil if paragraphs == EMPTY_ARRAY
        hold_text(paragraphs || (text && [{ text: text.to_s, font: font, paragraph_properties: paragraph_properties, end_paragraph_font: end_paragraph_font }]))
        # A file can have the settings of a text that is not there. They are those of a text that is given later.
        @settings = { font: font, paragraph_properties: paragraph_properties, end_paragraph_font: end_paragraph_font, text_body: @text_body }.compact.freeze if @paragraphs.empty?
        @text_body = nil if @paragraphs.empty?
        freeze
      end

      # Returns the shape that a drawing holds.
      #
      # @api private
      # @param held [Hash{Symbol => Object}] The shape as the reader of a drawing gives it, in the units
      #   and tokens of DrawingML.
      # @return [Elements::Shape]
      #: (Hash[Symbol, untyped] held) -> Elements::Shape
      def self.from_ooxml(held)
        new(**DslHelpers.written_shape(DslHelpers.nested_shape(held)))
      end

      # Returns the shape as the writer of a drawing takes it, in the units and tokens of DrawingML.
      #
      # @api private
      # @return [Hash{Symbol => Object}]
      #: () -> Hash[Symbol, untyped]
      def to_ooxml
        DslHelpers.ooxml_shape(filled_attributes)
      end

      # Returns a paragraph as a file gives it: one with a single run has the text and the font of the
      # run, and a text that is not there is empty.
      #
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Elements::DrawingTextParagraph entry) -> Elements::DrawingTextParagraph
      def self.paragraph(entry)
        Deprecation.warn_internal("Elements::Shape.paragraph")

        runs = entry.runs
        return entry if entry.text && runs.empty?
        return entry.with(runs: nil, text: entry.text || "") if runs.empty?
        return entry.with(runs: nil, text: runs.first.text || "", font: runs.first.font) if runs.one?

        if runs.all?(&:text)
          entry
        else
          entry.with(runs: runs.map { |run| run.text ? run : run.with(text: "") })
        end
      end

      # Returns whether the shape is hidden.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end

      # Returns whether the shape is published with the worksheet.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def published?
        @published ? true : false
      end

      # Returns whether the shape is locked when the sheet is protected. true when the shape does not say
      # so, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_with_sheet?
        @locks_with_sheet.nil? || @locks_with_sheet ? true : false
      end

      # Returns whether the shape is printed with the sheet. true when the shape does not say so, as in
      # ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def prints_with_sheet?
        @prints_with_sheet.nil? || @prints_with_sheet ? true : false
      end

      # Returns whether the text of the shape is locked when the sheet is protected. true when the shape does not say
      # so, as in ECMA-376.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_text?
        @locks_text.nil? || @locks_text ? true : false
      end

      # Returns whether the shape cannot be grouped with others.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_group?
        @no_group ? true : false
      end

      # Returns whether the shape cannot be rotated.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_rotation?
        @no_rotation ? true : false
      end

      # Returns the shape as the keywords of {WorksheetBuilder#shape}, without the attributes that are nil. A
      # text of one paragraph is given by +text:+, +font:+, +paragraph:+ (+paragraph_properties:+ from 0.6.0 on), and +end_paragraph_font:+, and one of
      # several paragraphs, or of a paragraph with several runs, by +paragraphs:+.
      #
      # @example
      #   shape = Elements::Shape.new(paragraphs: [{ text: "a" }, { text: "b" }])
      #   shape.to_h #=> { paragraphs: [{ text: "a" }, { text: "b" }] }
      #   shape.text #=> "a\nb"
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        (plain_text? ? super.except(:paragraphs) : super.except(:paragraph, *TEXT_KEYWORDS)).freeze
      end

      # Returns a new shape with the given attributes replaced. A part that is given, such as +line:+ or
      # +fill:+, replaces the whole part that the shape has, and nil removes it. +text:+ and +paragraphs:+
      # replace each other.
      #
      # @example
      #   shape = Elements::Shape.new(text: "Total", line: { color: "000000", width: 1.5 })
      #   shape.with(line: shape.line.with(width: 3)).line.width #=> 3.0
      #
      # @param discard_unsupported [Boolean] Whether the change may lose what the file has for this shape and the
      #   class does not hold, such as the theme style, which otherwise raises ArgumentError. It discards nothing by
      #   itself: a call that loses nothing returns the same with it.
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Shape]
      # @raise [ArgumentError] If a keyword is unknown, or a value is not what its keyword takes.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (?discard_unsupported: bool, **untyped changes) -> self
      def with(discard_unsupported: false, **changes)
        by_caller = !Deprecation.called_from_library?(through: "with")
        changes = OptionKeywords.held(self.class, changes, self) if by_caller
        return self if changes.empty?

        changed = super(**DslHelpers.resized_drawing(changes, to_h), **changes, **changed_text(changes))
        Ooxml::LostFormats.check!(self, changed, allowed: discard_unsupported) if by_caller
        changed
      end

      private

      # Holds the paragraphs of the text, and what they say in the attributes of a text.
      #: (untyped given) -> void
      def hold_text(given)
        @paragraphs = MetadataRecord.list(DrawingTextParagraph, :paragraphs, given).map { |entry| Shape.paragraph(entry) }
        @text = @paragraphs.map { |entry| entry.text || entry.runs.map(&:text).join }.join("\n") unless @paragraphs.empty?
        only = @paragraphs.one? ? @paragraphs.first : nil
        @font = only&.font
        @paragraph_properties = only&.paragraph_properties
        @end_paragraph_font = only&.end_paragraph_font
      end

      # Returns whether the attributes of a text of one paragraph say all of the text.
      #: () -> bool
      def plain_text?
        @paragraphs.one? && @paragraphs.first.runs.empty?
      end

      # Returns the attributes of the text after +changes+. A new text has the font and the settings
      # that the paragraphs had, those of a later one before those of an earlier one.
      #: (Hash[Symbol, untyped] changes) -> Hash[Symbol, untyped]
      def changed_text(changes)
        given = changes.slice(*TEXT_KEYWORDS)
        if changes.key?(:paragraphs)
          # No paragraphs with a new text are the new text, as in a shape that is made with both.
          given = EMPTY_HASH unless [nil, EMPTY_ARRAY].include?(changes[:paragraphs])
          return { **TEXT_KEYWORDS.to_h { |name| [name, nil] }, **given }
        end

        if @paragraphs.empty?
          text = "" unless given.compact.empty? && changes[:text_body].nil?
          { **@settings, text: text, **given, **changes.slice(:text_body) }
        elsif given.key?(:text) || (given.key?(:font) && @paragraphs.one?)
          { paragraphs: nil, **settings_of_text, **given }
        elsif given.empty? then EMPTY_HASH
        elsif @paragraphs.one? then { paragraphs: [@paragraphs.first.with(**given)] }
        else raise ArgumentError, "#{self.class.name.delete_prefix("Xlsxrb::")} takes :paragraphs or #{given.keys.first.inspect}, not both"
        end
      end

      #: () -> Hash[Symbol, untyped]
      def settings_of_text
        properties = @paragraphs.filter_map { |entry| entry.paragraph_properties&.deconstruct_keys(nil)&.compact }.reduce(:merge)
        fonts = @paragraphs.filter_map { |entry| entry.font || entry.runs.filter_map(&:font).last }
        { font: fonts.last, paragraph_properties: properties, end_paragraph_font: @paragraphs.filter_map(&:end_paragraph_font).last }
      end
    end
  end
end
