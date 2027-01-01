# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Represents an embedded image anchored to worksheet cells.
    # Coordinates (from_row, from_column, to_row, to_column) are 0-based.
    #
    # @example Access image properties
    #   image = sheet.images.first
    #   image.filename       #=> "image1.png"
    #   image.ref            #=> "B3"
    #   image.content_type   #=> "image/png"
    #   image.data           #=> "\x89PNG..."
    #
    # @example Read the border line and the crop of an image
    #   image = Elements::Image.new(filename: "a.png", line: { color: "FF0000", width: 1.5 }, source_rect: { top: 10 })
    #   image.line.width       #=> 1.5
    #   image.line.color.rgb   #=> "FF0000"
    #   image.source_rect.top  #=> 10.0
    #
    # @api public
    class Image
      include ValueObject
      include DeepFreeze
      singleton_class.prepend(StrictKeywords)

      KEY_ALIASES = { cx: :width_emu, cy: :height_emu }.freeze
      private_constant :KEY_ALIASES

      REMOVED_KEYWORDS = {
        line_color: "use line: { color: }", line_width: "use line: { width: } in points",
        src_rect: "use source_rect: in percent", alpha_mod_fix: "use alpha_modulation: in percent"
      }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      # The attributes that the writer takes by their names and with their values.
      WRITTEN_AS_HELD = %i[
        description title hidden macro no_change_aspect no_crop rotation edit_as locks_with_sheet prints_with_sheet published
      ].freeze
      # The attributes whose values {.new} checks as +image+ does.
      CHECKED_ATTRIBUTES = %i[line source_rect alpha_modulation].freeze
      private_constant :WRITTEN_AS_HELD, :CHECKED_ATTRIBUTES

      value_attributes(
        :name, :filename, :content_type, :data,
        :from_column, :from_row, :to_column, :to_row, :width_emu, :height_emu, :unmapped_data,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset,
        :description, :title, :hidden, :macro, :no_change_aspect, :no_crop,
        :line, :rotation, :source_rect, :alpha_modulation,
        :edit_as, :locks_with_sheet, :prints_with_sheet, :published
      )

      # Image or shape name, or nil.
      attr_reader :name #: String?
      # Name of the picture in the file (e.g. "image1.png"). A loaded workbook is written with this name unless another
      # picture has it or the name of a part cannot have it; a built workbook has the names of this library.
      attr_reader :filename #: String
      # MIME content type (e.g. "image/png").
      attr_reader :content_type #: String
      # Raw binary image data, or nil for a picture of a loaded workbook that is only linked to its file.
      attr_reader :data #: String?
      # 0-based starting column index.
      attr_reader :from_column #: Integer
      # 0-based starting row index.
      attr_reader :from_row #: Integer
      # 0-based ending column index, or nil for 1-cell anchors.
      attr_reader :to_column #: Integer?
      # 0-based ending row index, or nil for 1-cell anchors.
      attr_reader :to_row #: Integer?
      # Extent width in EMUs (English Metric Units), or nil.
      attr_reader :width_emu #: Integer?
      # Extent height in EMUs (English Metric Units), or nil.
      attr_reader :height_emu #: Integer?
      # Additional metadata from drawing XML.
      attr_reader :unmapped_data #: Hash[untyped, untyped]
      # Top-left horizontal offset in points, or nil.
      attr_reader :from_column_offset #: Float?
      # Top-left vertical offset in points, or nil.
      attr_reader :from_row_offset #: Float?
      # Bottom-right horizontal offset in points, or nil.
      attr_reader :to_column_offset #: Float?
      # Bottom-right vertical offset in points, or nil.
      attr_reader :to_row_offset #: Float?
      # Alternative text description (`descr`), or nil.
      attr_reader :description #: String?
      # Image title (`title`), or nil.
      attr_reader :title #: String?
      # Assigned macro name, or nil.
      attr_reader :macro #: String?
      # Border line, with its color and its width in points, or nil for an image without one.
      attr_reader :line #: Elements::DrawingLine?
      # Rotation in degrees, or nil.
      attr_reader :rotation #: Float?
      # Part of the image that is shown, with how much of each side is cropped in percent of the width or
      # height of the image, or nil for an image that is not cropped.
      attr_reader :source_rect #: Elements::SourceRect?
      # Opacity in percent, or nil for an image that states none.
      attr_reader :alpha_modulation #: Float?
      # Anchor resize behavior (:two_cell, :one_cell, :absolute), or nil.
      attr_reader :edit_as #: (Symbol | String)?

      # Mapping from supported image file extensions to MIME content types.
      MIME_TYPES = {
        "png" => "image/png",
        "jpg" => "image/jpeg",
        "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "svg" => "image/svg+xml",
        "tif" => "image/tiff",
        "tiff" => "image/tiff",
        "bmp" => "image/bmp",
        "webp" => "image/webp",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf"
      }.freeze

      # @param filename [String] Target filename (e.g. "image1.png"). Its extension is a key of {MIME_TYPES}; any other
      #   one warns and will raise ArgumentError in version 0.6.0.
      # @param name [String, nil] Image or shape name.
      # @param content_type [String, nil] MIME content type (e.g. "image/png").
      # @param data [String, nil] Raw binary image data.
      # @param from_column [Integer, nil] 0-based starting column index.
      # @param from_row [Integer] 0-based starting row index.
      # @param to_column [Integer, nil] 0-based ending column index (nil for 1-cell anchor).
      # @param to_row [Integer, nil] 0-based ending row index (nil for 1-cell anchor).
      # @param width_emu [Integer, nil] Extent width in EMUs (English Metric Units).
      # @param height_emu [Integer, nil] Extent height in EMUs (English Metric Units).
      # @param unmapped_data [Hash] Additional metadata from drawing XML.
      # @param from_column_offset [Integer, Float, nil] Top-left horizontal offset in points.
      # @param from_row_offset [Integer, Float, nil] Top-left vertical offset in points.
      # @param to_column_offset [Integer, Float, nil] Bottom-right horizontal offset in points.
      # @param to_row_offset [Integer, Float, nil] Bottom-right vertical offset in points.
      # @param description [String, nil] Alternative text description (`descr`).
      # @param title [String, nil] Image title (`title`).
      # @param hidden [Boolean, nil] Whether the image is hidden.
      # @param macro [String, nil] Assigned macro name.
      # @param no_change_aspect [Boolean, nil] Whether aspect ratio lock (`noChangeAspect`) is set.
      # @param no_crop [Boolean, nil] Whether crop lock (`noCrop`) is set.
      # @param line [Elements::DrawingLine, Hash, nil] Border line: `{ color:, width: }`, the width in points.
      # @param rotation [Integer, Float, nil] Rotation in degrees.
      # @param source_rect [Elements::SourceRect, Hash, nil] Source crop rectangle with its sides in percent
      #   (`{ top:, bottom:, left:, right: }`, -100 to 100).
      # @param alpha_modulation [Integer, Float, nil] Opacity in percent, 0 to 100.
      # @param edit_as [Symbol, String, nil] Anchor resize behavior (:two_cell, :one_cell, :absolute).
      # @param locks_with_sheet [Boolean, nil] Whether object locks with worksheet protection (`fLocksWithSheet`).
      # @param prints_with_sheet [Boolean, nil] Whether object is printed with worksheet (`fPrintsWithSheet`).
      # @param published [Boolean, nil] Whether object is published (`fPublished`).
      # @raise [ArgumentError] If +filename:+ or +data:+ is not a String, or +line:+, +source_rect:+, or
      #   +alpha_modulation:+ has a value its keyword of +image+ rejects.
      #: (filename: String, ?name: String?, ?content_type: String?, ?data: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer?, ?width_emu: Integer?, ?height_emu: Integer?, ?unmapped_data: Hash[untyped, untyped], ?from_column_offset: Numeric?, ?from_row_offset: Numeric?, ?to_column_offset: Numeric?, ?to_row_offset: Numeric?, ?description: String?, ?title: String?, ?hidden: bool?, ?macro: String?, ?no_change_aspect: bool?, ?no_crop: bool?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?rotation: Numeric?, ?source_rect: (Elements::SourceRect | Hash[Symbol, untyped])?, ?alpha_modulation: (Integer | Float)?, ?edit_as: (Symbol | String)?, ?locks_with_sheet: bool?, ?prints_with_sheet: bool?, ?published: bool?) -> void
      def initialize(filename:, name: nil, content_type: nil, data: nil, from_column: nil, from_row: 0,
                     to_column: nil, to_row: nil, width_emu: nil, height_emu: nil, unmapped_data: EMPTY_HASH,
                     from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil,
                     description: nil, title: nil, hidden: nil, macro: nil, no_change_aspect: nil, no_crop: nil,
                     line: nil, rotation: nil, source_rect: nil, alpha_modulation: nil,
                     edit_as: nil, locks_with_sheet: nil, prints_with_sheet: nil, published: nil)
        checked = DslHelpers.held_image_keywords({ line: line, source_rect: source_rect, alpha_modulation: alpha_modulation }, "Elements::Image")
        @name = name
        @filename = filename
        written = self.class.content_type_of(filename)
        DslHelpers.reject_value("Elements::Image data", "a String", data) unless data.nil? || data.is_a?(String)
        @content_type = content_type || written
        @data = data&.b
        @from_column = from_column || 0
        @from_row = from_row
        @to_column = to_column
        @to_row = to_row
        @width_emu = width_emu
        @height_emu = height_emu
        @unmapped_data = unmapped_data
        @from_column_offset = MetadataRecord.float(from_column_offset)
        @from_row_offset = MetadataRecord.float(from_row_offset)
        @to_column_offset = MetadataRecord.float(to_column_offset)
        @to_row_offset = MetadataRecord.float(to_row_offset)
        @description = description
        @title = title
        @hidden = hidden
        @macro = macro
        @no_change_aspect = no_change_aspect
        @no_crop = no_crop
        parts = Image.parts_from_ooxml(checked)
        @line = parts.fetch(:line)
        @rotation = MetadataRecord.float(rotation)
        @source_rect = parts.fetch(:source_rect)
        @alpha_modulation = parts.fetch(:alpha_modulation)
        @edit_as = Enums.from_xml(:edit_as, edit_as)
        @locks_with_sheet = locks_with_sheet
        @prints_with_sheet = prints_with_sheet
        @published = published
        freeze
      end

      # Returns the border line, the source rectangle, and the opacity of an image that a file, or a
      # builder, holds in the units and tokens of DrawingML.
      #
      # @param held [Hash{Symbol => Object}] +line_color+, +line_width+, +src_rect+, and +alpha_mod_fix+.
      # @return [Hash{Symbol => Object}]
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Hash[Symbol, untyped] held) -> Hash[Symbol, untyped]
      def self.parts_from_ooxml(held)
        Deprecation.warn_internal("Elements::Image.parts_from_ooxml")

        sides = held[:src_rect].to_h.compact.transform_values { |side| DrawingUnits.from_ooxml(side, :percent) }
        {
          line: DrawingLine.from_ooxml(color: held[:line_color], width: held[:line_width]),
          source_rect: (SourceRect.new(**sides) unless sides.empty?),
          alpha_modulation: DrawingUnits.from_ooxml(held[:alpha_mod_fix], :percent)
        }
      end

      # Returns the image that a file, or a builder, holds. Unlike {.new}, it takes the numbers that a
      # file has outside the ranges of +image+.
      #
      # @param held [Hash{Symbol => Object}] What {.parts_from_ooxml} takes.
      # @param attributes [Hash{Symbol => Object}] The other keywords of {.new}.
      # @return [Image]
      # @api private
      #: (Hash[Symbol, untyped] held, **untyped attributes) -> Image
      def self.from_ooxml(held, **attributes)
        new(**attributes).holding(parts_from_ooxml(held))
      end

      # Returns the border line, the source rectangle, and the opacity in the units and tokens of
      # DrawingML, as the writer takes them. A part that the image does not have has no key.
      #
      # @return [Hash{Symbol => Object}]
      # @api private
      # @rbs %a{rbs:test:skip}
      #: () -> Hash[Symbol, untyped]
      def ooxml_parts
        Deprecation.warn_internal("Elements::Image#ooxml_parts")

        parts = { line_width: line&.width, alpha_mod_fix: alpha_modulation }
        units = { line_width: :points, alpha_mod_fix: :percent }
        held = parts.compact.to_h { |name, value| [name, DrawingUnits.to_ooxml(value, units.fetch(name))] } #: Hash[Symbol, untyped]
        color = line&.color
        held[:line_color] = color.to_ooxml if color
        held[:src_rect] = source_rect.to_h.transform_values { |side| DrawingUnits.to_ooxml(side, :percent) } if source_rect
        held
      end

      # Returns the image as the writer of a drawing takes it, in the units and tokens of DrawingML.
      #
      # @api private
      # @return [Hash{Symbol => Object}]
      #: () -> Hash[Symbol, untyped]
      def to_ooxml
        place = {
          from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row,
          from_col_off: from_column_offset, from_row_off: from_row_offset, to_col_off: to_column_offset, to_row_off: to_row_offset
        }
        held = { **to_h.slice(*WRITTEN_AS_HELD), **place, name: name, width_emu: width_emu, height_emu: height_emu }.compact
        extension = filename ? File.extname(filename.to_s).delete_prefix(".").downcase : "png"
        { **unmapped_data.to_h, **held, **ooxml_parts, file_data: data, ext: extension }
      end

      # Returns the image with +parts+ as they are.
      #
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Hash[Symbol, untyped] parts) -> self
      def holding(parts)
        Deprecation.warn_internal("Elements::Image#holding")

        image = dup
        parts.each { |name, value| image.instance_variable_set(:"@#{name}", value) }
        image.freeze
      end

      # Returns a new image with the given attributes replaced; nil clears an attribute. The
      # content type follows a new +filename:+, whose extension is what a file is written with.
      #
      # @param discard_unsupported [Boolean] Whether the change may lose what the file has for this picture and the
      #   class does not hold, such as its link or its shadow, which otherwise raises ArgumentError. It discards nothing by
      #   itself: a call that loses nothing returns the same with it.
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Image]
      # @raise [ArgumentError] If the change loses a format of the file and +discard_unsupported:+ is not true.
      # @api public
      # @rbs %a{rbs:test:skip}
      #: (?discard_unsupported: bool, **untyped changes) -> self
      def with(discard_unsupported: false, **changes)
        return self if changes.empty?

        # What a file gave is kept as it is, and only what is given is checked.
        kept = CHECKED_ATTRIBUTES.reject { |name| changes.key?(name) }.to_h { |name| [name, public_send(name)] }
        cleared = kept.transform_values { nil } #: Hash[Symbol, untyped]
        cleared[:content_type] = nil if changes.key?(:filename)
        # The link of a picture is to the file of its old data.
        cleared[:unmapped_data] = unmapped_data.except(:link) if changes.key?(:data) && changes[:data] != data
        written = self.class.content_type_of(changes.fetch(:filename, filename))
        raise ArgumentError, "The content_type given to Elements::Image#with is not written; the extension of filename: gives it, #{written.inspect}" if ![nil, content_type, written].include?(changes[:content_type]) && !Deprecation.called_from_library?

        changed = super(**cleared, **DslHelpers.resized_drawing(changes, to_h), **changes).holding(kept)
        # What a loaded image keeps of its file depends on the attributes of the result, which has the parts that super was not given.
        changed = @kept.carry(self, changed) if @kept
        Ooxml::LostFormats.check!(self, changed, allowed: discard_unsupported) unless Deprecation.called_from_library?
        changed
      end

      # Returns the content type that a file gives an image with this name.
      #
      # @raise [ArgumentError] If the name is not a String.
      # @api private
      #: (String | Symbol filename) -> String
      def self.content_type_of(filename)
        filename = filename.name if filename.is_a?(Symbol)
        DslHelpers.reject_value("Elements::Image filename", "a String", filename) unless filename.is_a?(String)
        MIME_TYPES.fetch(File.extname(filename).delete_prefix(".").downcase, "application/octet-stream")
      end

      # Returns whether the image is hidden.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def hidden?
        @hidden ? true : false
      end

      # Returns whether the image aspect ratio lock (`noChangeAspect`) is enabled.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_change_aspect?
        @no_change_aspect ? true : false
      end

      # Returns whether the image crop lock (`noCrop`) is enabled.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def no_crop?
        @no_crop ? true : false
      end

      # Returns whether the image locks with the sheet when protected (`fLocksWithSheet`).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def locks_with_sheet?
        @locks_with_sheet.nil? || @locks_with_sheet ? true : false
      end

      # Returns whether the image is printed with the sheet (`fPrintsWithSheet`).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def prints_with_sheet?
        @prints_with_sheet.nil? || @prints_with_sheet ? true : false
      end

      # Returns whether the image is marked published (`fPublished`).
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def published?
        @published ? true : false
      end

      # Returns the top-left cell coordinate reference string (e.g. "A1").
      #
      # @return [String]
      # @api public
      #: () -> String
      def ref
        "#{Cell._column_letter(from_column)}#{from_row + 1}".freeze
      end

      # Returns the bottom-right cell coordinate reference string (e.g. "B5"), or nil for 1-cell anchors.
      #
      # @return [String, nil]
      # @api public
      #: () -> String?
      def to_cell_ref
        return nil if to_column.nil? || to_row.nil?

        "#{Cell._column_letter(to_column)}#{to_row + 1}".freeze
      end

      # Returns whether this image uses a one-cell anchor.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def one_cell_anchor?
        to_column.nil? || to_row.nil?
      end

      # Returns whether this image uses a two-cell anchor.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def two_cell_anchor?
        !one_cell_anchor?
      end

      # Converts this image metadata into a Hash, omitting nil values and internal `:unmapped_data`.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        attributes = super.except(:unmapped_data).compact
        attributes[:line] = line.to_h if line
        attributes[:source_rect] = source_rect.to_h if source_rect
        attributes.freeze
      end

      # Returns the size of the binary image data in bytes.
      #
      # @return [Integer]
      # @api public
      #: () -> Integer
      def bytesize
        data ? data.bytesize : 0
      end

      # Writes the image data directly to a file on disk.
      #
      # @param path [String] Target file path.
      # @return [Integer] Number of bytes written.
      # @api public
      #: (String path) -> Integer
      def write_to(path)
        raise Error, "No image binary data available to write" unless data

        File.binwrite(path, data)
      end
    end
  end
end
