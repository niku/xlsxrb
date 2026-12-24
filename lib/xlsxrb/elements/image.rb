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
    # @api public
    class Image
      include ValueObject
      include DeepFreeze
      singleton_class.prepend(StrictKeywords)

      KEY_ALIASES = { cx: :width_emu, cy: :height_emu }.freeze

      value_attributes(
        :name, :filename, :content_type, :data,
        :from_column, :from_row, :to_column, :to_row, :width_emu, :height_emu, :unmapped_data,
        :from_column_offset, :from_row_offset, :to_column_offset, :to_row_offset,
        :description, :title, :hidden, :macro, :no_change_aspect, :no_crop,
        :line_color, :line_width, :rotation, :src_rect, :alpha_mod_fix,
        :edit_as, :locks_with_sheet, :prints_with_sheet, :published
      )

      # Image or shape name, or nil.
      attr_reader :name #: String?
      # Target filename (e.g. "image1.png").
      attr_reader :filename #: String
      # MIME content type (e.g. "image/png").
      attr_reader :content_type #: String
      # Raw binary image data, or nil.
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
      # Border line RGB hex string or scheme hash, or nil.
      attr_reader :line_color #: (String | Hash[Symbol, untyped])?
      # Border line width in EMUs, or nil.
      attr_reader :line_width #: Integer?
      # Rotation angle in 60,000ths of a degree, or nil.
      attr_reader :rotation #: Integer?
      # Source crop rectangle (`{ top:, bottom:, left:, right: }`), or nil.
      attr_reader :src_rect #: Elements::SourceRect?
      # Fixed alpha opacity modifier in 1,000ths of a percent, or nil.
      attr_reader :alpha_mod_fix #: Integer?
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
      # @param line_color [String, Hash, nil] Border line RGB hex string or `{ scheme: }` hash.
      # @param line_width [Integer, nil] Border line width in EMUs.
      # @param rotation [Integer, nil] Rotation angle in 60,000ths of a degree.
      # @param src_rect [Elements::SourceRect, Hash, nil] Source crop rectangle: an {Elements::SourceRect},
      #   or a Hash of its keywords (`{ top:, bottom:, left:, right: }`).
      # @param alpha_mod_fix [Integer, nil] Fixed alpha opacity modifier in 1,000ths of a percent.
      # @param edit_as [Symbol, String, nil] Anchor resize behavior (:two_cell, :one_cell, :absolute).
      # @param locks_with_sheet [Boolean, nil] Whether object locks with worksheet protection (`fLocksWithSheet`).
      # @param prints_with_sheet [Boolean, nil] Whether object is printed with worksheet (`fPrintsWithSheet`).
      # @param published [Boolean, nil] Whether object is published (`fPublished`).
      #: (filename: String, ?name: String?, ?content_type: String?, ?data: String?, ?from_column: Integer?, ?from_row: Integer, ?to_column: Integer?, ?to_row: Integer?, ?width_emu: Integer?, ?height_emu: Integer?, ?unmapped_data: Hash[untyped, untyped], ?from_column_offset: Integer?, ?from_row_offset: Integer?, ?to_column_offset: Integer?, ?to_row_offset: Integer?, ?description: String?, ?title: String?, ?hidden: bool?, ?macro: String?, ?no_change_aspect: bool?, ?no_crop: bool?, ?line_color: (String | Hash[Symbol, untyped])?, ?line_width: Integer?, ?rotation: Integer?, ?src_rect: (Elements::SourceRect | Hash[Symbol, untyped])?, ?alpha_mod_fix: Integer?, ?edit_as: (Symbol | String)?, ?locks_with_sheet: bool?, ?prints_with_sheet: bool?, ?published: bool?) -> void
      def initialize(filename:, name: nil, content_type: nil, data: nil, from_column: nil, from_row: 0,
                     to_column: nil, to_row: nil, width_emu: nil, height_emu: nil, unmapped_data: EMPTY_HASH,
                     from_column_offset: nil, from_row_offset: nil, to_column_offset: nil, to_row_offset: nil,
                     description: nil, title: nil, hidden: nil, macro: nil, no_change_aspect: nil, no_crop: nil,
                     line_color: nil, line_width: nil, rotation: nil, src_rect: nil, alpha_mod_fix: nil,
                     edit_as: nil, locks_with_sheet: nil, prints_with_sheet: nil, published: nil)
        @name = name
        @filename = filename
        ext = File.extname(filename).delete_prefix(".").downcase
        @content_type = content_type || MIME_TYPES[ext] || "application/octet-stream"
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
        @line_color = line_color
        @line_width = line_width
        @rotation = rotation
        @src_rect = MetadataRecord.part(SourceRect, :src_rect, src_rect)
        @alpha_mod_fix = alpha_mod_fix
        @edit_as = Enums.from_xml(:edit_as, edit_as)
        @locks_with_sheet = locks_with_sheet
        @prints_with_sheet = prints_with_sheet
        @published = published
        freeze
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
        attributes[:src_rect] = src_rect.to_hash if src_rect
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
