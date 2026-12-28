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

      # The keywords that 0.4.0 holds in place of the ones an image holds today, each with the
      # attributes it gives.
      REPLACING_KEYWORDS = Ractor.make_shareable({ line: %i[line_color line_width], source_rect: %i[src_rect], alpha_modulation: %i[alpha_mod_fix] })
      private_constant :REPLACING_KEYWORDS

      value_attributes(
        :name, :filename, :content_type, :data,
        :from_column, :from_row, :to_column, :to_row, :width_emu, :height_emu, :unmapped_data,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset,
        :description, :title, :hidden, :macro, :no_change_aspect, :no_crop,
        :line_color, :line_width, :rotation, :src_rect, :alpha_mod_fix,
        :edit_as, :locks_with_sheet, :prints_with_sheet, :published,
        extra_keywords: %i[line source_rect alpha_modulation]
      )

      # Image or shape name, or nil.
      attr_reader :name #: String?
      # Target filename (e.g. "image1.png").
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
      # Top-left horizontal offset in EMUs, or nil.
      attr_reader :from_column_offset #: Integer?
      # Top-left vertical offset in EMUs, or nil.
      attr_reader :from_row_offset #: Integer?
      # Bottom-right horizontal offset in EMUs, or nil.
      attr_reader :to_column_offset #: Integer?
      # Bottom-right vertical offset in EMUs, or nil.
      attr_reader :to_row_offset #: Integer?
      # Alternative text description (`descr`), or nil.
      attr_reader :description #: String?
      # Image title (`title`), or nil.
      attr_reader :title #: String?
      # Assigned macro name, or nil.
      attr_reader :macro #: String?
      # Rotation angle in 60,000ths of a degree, or nil.
      attr_reader :rotation #: Integer?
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

      # @param filename [String] Target filename (e.g. "image1.png").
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
      # @param from_column_offset [Integer, nil] Top-left horizontal offset in EMUs.
      # @param from_row_offset [Integer, nil] Top-left vertical offset in EMUs.
      # @param to_column_offset [Integer, nil] Bottom-right horizontal offset in EMUs.
      # @param to_row_offset [Integer, nil] Bottom-right vertical offset in EMUs.
      # @param description [String, nil] Alternative text description (`descr`).
      # @param title [String, nil] Image title (`title`).
      # @param hidden [Boolean, nil] Whether the image is hidden.
      # @param macro [String, nil] Assigned macro name.
      # @param no_change_aspect [Boolean, nil] Whether aspect ratio lock (`noChangeAspect`) is set.
      # @param no_crop [Boolean, nil] Whether crop lock (`noCrop`) is set.
      # @param line_color [String, Hash, nil] Border line RGB hex string or `{ scheme: }` hash. 0.4.0 takes +line:+ in its place.
      # @param line_width [Integer, nil] Border line width in EMUs. 0.4.0 takes +line:+ in its place.
      # @param rotation [Integer, nil] Rotation angle in 60,000ths of a degree.
      # @param src_rect [Elements::SourceRect, Hash, nil] Source crop rectangle: an {Elements::SourceRect},
      #   or a Hash of its keywords (`{ top:, bottom:, left:, right: }`), in 1,000ths of a percent.
      #   0.4.0 takes +source_rect:+ in its place.
      # @param alpha_mod_fix [Integer, nil] Fixed alpha opacity modifier in 1,000ths of a percent.
      #   0.4.0 takes +alpha_modulation:+ in its place.
      # @param edit_as [Symbol, String, nil] Anchor resize behavior (:two_cell, :one_cell, :absolute).
      # @param locks_with_sheet [Boolean, nil] Whether object locks with worksheet protection (`fLocksWithSheet`).
      # @param prints_with_sheet [Boolean, nil] Whether object is printed with worksheet (`fPrintsWithSheet`).
      # @param published [Boolean, nil] Whether object is published (`fPublished`).
      # @param line [Elements::DrawingLine, Hash, nil] Border line: `{ color:, width: }`, the width in points.
      #   Not together with +line_color:+ or +line_width:+.
      # @param source_rect [Elements::SourceRect, Hash, nil] Source crop rectangle with its sides in percent
      #   (`{ top:, bottom:, left:, right: }`, -100 to 100). Not together with +src_rect:+.
      # @param alpha_modulation [Integer, Float, nil] Opacity in percent, 0 to 100. Not together with +alpha_mod_fix:+.
      # @raise [ArgumentError] If +line:+, +source_rect:+, or +alpha_modulation:+ is given together with the
      #   keyword it replaces, or has a value its keyword of +image+ rejects.
      #: (filename: String, ?name: String?, ?content_type: String?, ?data: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer?, ?width_emu: Integer?, ?height_emu: Integer?, ?unmapped_data: Hash[untyped, untyped], ?from_column_offset: Integer?, ?from_row_offset: Integer?, ?to_column_offset: Integer?, ?to_row_offset: Integer?, ?description: String?, ?title: String?, ?hidden: bool?, ?macro: String?, ?no_change_aspect: bool?, ?no_crop: bool?, ?line_color: (String | Hash[Symbol, untyped])?, ?line_width: Integer?, ?rotation: Integer?, ?src_rect: (Elements::SourceRect | Hash[Symbol, untyped])?, ?alpha_mod_fix: Integer?, ?edit_as: (Symbol | String)?, ?locks_with_sheet: bool?, ?prints_with_sheet: bool?, ?published: bool?, ?line: (Elements::DrawingLine | Hash[Symbol, untyped])?, ?source_rect: (Elements::SourceRect | Hash[Symbol, untyped])?, ?alpha_modulation: (Integer | Float)?) -> void
      def initialize(filename:, name: nil, content_type: nil, data: nil, from_column: nil, from_row: 0,
                     to_column: nil, to_row: nil, width_emu: nil, height_emu: nil, unmapped_data: EMPTY_HASH,
                     from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil,
                     description: nil, title: nil, hidden: nil, macro: nil, no_change_aspect: nil, no_crop: nil,
                     line_color: nil, line_width: nil, rotation: nil, src_rect: nil, alpha_mod_fix: nil,
                     edit_as: nil, locks_with_sheet: nil, prints_with_sheet: nil, published: nil,
                     line: nil, source_rect: nil, alpha_modulation: nil)
        held = DslHelpers.held_image_keywords(
          {
            line_color: line_color, line_width: line_width, src_rect: src_rect, alpha_mod_fix: alpha_mod_fix,
            line: line, source_rect: source_rect, alpha_modulation: alpha_modulation
          }.compact, "Elements::Image"
        )
        @name = name
        @filename = filename
        @content_type = content_type || self.class.content_type_of(filename)
        @data = data&.b
        @from_column = from_column || 0
        @from_row = from_row
        @to_column = to_column
        @to_row = to_row
        @width_emu = width_emu
        @height_emu = height_emu
        @unmapped_data = unmapped_data
        @from_column_offset = from_column_offset
        @from_row_offset = from_row_offset
        @to_column_offset = to_column_offset
        @to_row_offset = to_row_offset
        @description = description
        @title = title
        @hidden = hidden
        @macro = macro
        @no_change_aspect = no_change_aspect
        @no_crop = no_crop
        @line_color = held[:line_color]
        @line_width = held[:line_width]
        @rotation = rotation
        @src_rect = MetadataRecord.part(SourceRect, :src_rect, held[:src_rect])
        @alpha_mod_fix = held[:alpha_mod_fix]
        @edit_as = Enums.from_xml(:edit_as, edit_as)
        @locks_with_sheet = locks_with_sheet
        @prints_with_sheet = prints_with_sheet
        @published = published
        freeze
      end

      # Returns the border line of the image, or nil for an image without one.
      #
      # @return [Elements::DrawingLine, nil]
      # @api public
      #: () -> Elements::DrawingLine?
      def line
        DrawingLine.from_ooxml(color: @line_color, width: @line_width)
      end

      # Returns the part of the image that is shown, with how much of each side is cropped in
      # percent of the width or height of the image, or nil for an image that is not cropped.
      #
      # @return [Elements::SourceRect, nil]
      # @api public
      #: () -> Elements::SourceRect?
      def source_rect
        return nil unless @src_rect

        SourceRect.new(**@src_rect.to_h.transform_values { |side| DrawingUnits.from_ooxml(side, :percent) })
      end

      # Returns the opacity of the image in percent, or nil for an image that states none.
      #
      # @return [Float, nil]
      # @api public
      #: () -> Float?
      def alpha_modulation
        DrawingUnits.from_ooxml(@alpha_mod_fix, :percent)
      end

      # Returns the color of the border line as an RGB String or a Hash of a scheme color, or nil.
      #
      # @return [String, Hash{Symbol => Object}, nil]
      # @deprecated Removed in 0.4.0. Read {#line}, whose +color+ holds it.
      # @api public
      #: () -> (String | Hash[Symbol, untyped])?
      def line_color
        Deprecation.warn("Elements::Image#line_color is deprecated and will be removed in 0.4.0; read line, whose color holds it.")
        @line_color
      end

      # Returns the width of the border line in EMUs, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Read {#line}, whose +width+ holds it in points.
      # @api public
      #: () -> Integer?
      def line_width
        Deprecation.warn("Elements::Image#line_width is deprecated and will be removed in 0.4.0; read line, whose width holds it in points.")
        @line_width
      end

      # Returns the part of the image that is shown, with its sides in 1,000ths of a percent, or nil.
      #
      # @return [Elements::SourceRect, nil]
      # @deprecated Removed in 0.4.0. Read {#source_rect}, which holds the sides in percent.
      # @api public
      #: () -> Elements::SourceRect?
      def src_rect
        Deprecation.warn("Elements::Image#src_rect is deprecated and will be removed in 0.4.0; read source_rect, which holds the sides in percent.")
        @src_rect
      end

      # Returns the opacity of the image in 1,000ths of a percent, or nil.
      #
      # @return [Integer, nil]
      # @deprecated Removed in 0.4.0. Read {#alpha_modulation}, which holds it in percent.
      # @api public
      #: () -> Integer?
      def alpha_mod_fix
        Deprecation.warn("Elements::Image#alpha_mod_fix is deprecated and will be removed in 0.4.0; read alpha_modulation, which holds it in percent.")
        @alpha_mod_fix
      end

      # Returns a new image with the given attributes replaced. +line:+, +source_rect:+, and
      # +alpha_modulation:+ replace what +line_color+ and +line_width+, +src_rect+, and
      # +alpha_mod_fix+ hold, and nil for one of them clears it. The content type follows a new
      # +filename:+, whose extension is what a file is written with.
      #
      # @param changes [Hash{Symbol => Object}] Attribute overrides.
      # @return [Image]
      # @api public
      #: (**untyped changes) -> self
      def with(**changes)
        cleared = REPLACING_KEYWORDS.slice(*changes.keys).values.flatten.to_h { |name| [name, nil] }
        cleared[:content_type] = nil if changes.key?(:filename)
        # The link of a picture is to the file of its old data.
        cleared[:unmapped_data] = unmapped_data.except(:link) if changes.key?(:data) && changes[:data] != data
        written = self.class.content_type_of(changes.fetch(:filename, filename))
        DslHelpers.warn_unwritten_value("The content_type given to Elements::Image#with is not written; the extension of filename: gives it, and #{written.inspect} is written") if ![nil, content_type, written].include?(changes[:content_type]) && !Deprecation.called_from_library?
        super(**cleared, **DslHelpers.resized_drawing(changes, to_h), **changes)
      end

      # Returns the content type that a file gives an image with this name.
      #
      # @api private
      #: (String filename) -> String
      def self.content_type_of(filename)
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

      # Converts this image metadata into a Hash, omitting internal `:unmapped_data`.
      #
      # @return [Hash{Symbol => Object}]
      # @api public
      #: () -> Hash[Symbol, untyped]
      def to_h
        attributes = super.except(:unmapped_data)
        attributes[:src_rect] = @src_rect.to_h if @src_rect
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
