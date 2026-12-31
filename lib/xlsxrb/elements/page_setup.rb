# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Worksheet page setup properties (<pageSetup>).
    # @api public
    class PageSetup
      include MetadataRecord

      value_attributes(
        :paper_size, :orientation, :scale, :fit_to_width, :fit_to_height,
        :first_page_number, :use_first_page_number, :black_and_white, :draft,
        :cell_comments, :use_printer_defaults, :copies, :id,
        :page_order, :horizontal_dpi, :vertical_dpi, :cell_errors, :paper_width, :paper_height
      )

      ATTRIBUTE_TYPES = {
        paper_size: AttributeTypes::UNSIGNED_INT, scale: (10..400),
        fit_to_width: AttributeTypes::UNSIGNED_INT, fit_to_height: AttributeTypes::UNSIGNED_INT,
        first_page_number: AttributeTypes::UNSIGNED_INT, use_first_page_number: :boolean,
        black_and_white: :boolean, draft: :boolean, use_printer_defaults: :boolean,
        copies: AttributeTypes::UNSIGNED_INT, id: :string,
        horizontal_dpi: AttributeTypes::UNSIGNED_INT, vertical_dpi: AttributeTypes::UNSIGNED_INT,
        paper_width: :length, paper_height: :length
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      # Paper size code (e.g. 9 for A4, 1 for Letter).
      attr_reader :paper_size #: Integer?
      # Page orientation (:default, :portrait, :landscape).
      attr_reader :orientation #: (Symbol | String)?
      # Print scaling percentage (10..400).
      attr_reader :scale #: Integer?
      # Number of horizontal pages to fit onto.
      attr_reader :fit_to_width #: Integer?
      # Number of vertical pages to fit onto.
      attr_reader :fit_to_height #: Integer?
      # Starting page number.
      attr_reader :first_page_number #: Integer?
      # Cell comment printing mode (:none, :as_displayed, :at_end).
      attr_reader :cell_comments #: (Symbol | String)?
      # Number of copies to print.
      attr_reader :copies #: Integer?
      # Relationship ID referencing a binary printer settings part.
      attr_reader :id #: String?
      # Page numbering order (:down_then_over, :over_then_down).
      attr_reader :page_order #: (Symbol | String)?
      # Horizontal print resolution in DPI.
      attr_reader :horizontal_dpi #: Integer?
      # Vertical print resolution in DPI.
      attr_reader :vertical_dpi #: Integer?
      # How cells with an error are printed (:displayed, :blank, :dash, or :na for "#N/A").
      attr_reader :cell_errors #: (Symbol | String)?
      # Width of a paper that has no paper size code, with its unit (e.g. "210mm").
      attr_reader :paper_width #: String?
      # Height of a paper that has no paper size code, with its unit (e.g. "297mm").
      attr_reader :paper_height #: String?

      #: (?paper_size: Integer?, ?orientation: (Symbol | String)?, ?scale: Integer?, ?fit_to_width: Integer?, ?fit_to_height: Integer?, ?first_page_number: Integer?, ?use_first_page_number: bool?, ?black_and_white: bool?, ?draft: bool?, ?cell_comments: (Symbol | String)?, ?use_printer_defaults: bool?, ?copies: Integer?, ?id: String?, ?page_order: (Symbol | String)?, ?horizontal_dpi: Integer?, ?vertical_dpi: Integer?, ?cell_errors: (Symbol | String)?, ?paper_width: String?, ?paper_height: String?) -> void
      def initialize(paper_size: nil, orientation: nil, scale: nil, fit_to_width: nil, fit_to_height: nil, first_page_number: nil, use_first_page_number: nil, black_and_white: nil, draft: nil, cell_comments: nil, use_printer_defaults: nil, copies: nil, id: nil, page_order: nil, horizontal_dpi: nil, vertical_dpi: nil, cell_errors: nil, paper_width: nil, paper_height: nil)
        @paper_size = paper_size
        @orientation = Enums.from_xml(:orientation, orientation)
        @scale = scale
        @fit_to_width = fit_to_width
        @fit_to_height = fit_to_height
        @first_page_number = first_page_number
        @use_first_page_number = use_first_page_number
        @black_and_white = black_and_white
        @draft = draft
        @cell_comments = Enums.from_xml(:cell_comments, cell_comments)
        @use_printer_defaults = use_printer_defaults
        @copies = copies
        @id = id
        @page_order = Enums.from_xml(:page_order, page_order)
        @horizontal_dpi = horizontal_dpi
        @vertical_dpi = vertical_dpi
        @cell_errors = Enums.from_xml(:cell_errors, cell_errors)
        @paper_width = paper_width
        @paper_height = paper_height
        freeze
      end

      # Returns whether black and white print mode is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def black_and_white?
        @black_and_white ? true : false
      end

      # Returns whether draft print mode is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def draft?
        @draft ? true : false
      end

      # Returns whether first page number is used.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def use_first_page_number?
        @use_first_page_number ? true : false
      end

      # Returns whether printer defaults are used (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def use_printer_defaults?
        @use_printer_defaults.nil? || @use_printer_defaults ? true : false
      end
    end

    # Worksheet page margins (<pageMargins>).
    # @api public
    class PageMargins
      include MetadataRecord

      value_attributes :left, :right, :top, :bottom, :header, :footer

      ATTRIBUTE_TYPES = {
        left: AttributeTypes::NON_NEGATIVE, right: AttributeTypes::NON_NEGATIVE,
        top: AttributeTypes::NON_NEGATIVE, bottom: AttributeTypes::NON_NEGATIVE,
        header: AttributeTypes::NON_NEGATIVE, footer: AttributeTypes::NON_NEGATIVE
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      # Left margin in inches.
      attr_reader :left #: (Float | Integer)?
      # Right margin in inches.
      attr_reader :right #: (Float | Integer)?
      # Top margin in inches.
      attr_reader :top #: (Float | Integer)?
      # Bottom margin in inches.
      attr_reader :bottom #: (Float | Integer)?
      # Header margin in inches.
      attr_reader :header #: (Float | Integer)?
      # Footer margin in inches.
      attr_reader :footer #: (Float | Integer)?

      # A margin given as an Integer is held as the Float that a file gives for it.
      #
      #: (?left: (Float | Integer)?, ?right: (Float | Integer)?, ?top: (Float | Integer)?, ?bottom: (Float | Integer)?, ?header: (Float | Integer)?, ?footer: (Float | Integer)?) -> void
      def initialize(left: nil, right: nil, top: nil, bottom: nil, header: nil, footer: nil)
        @left = MetadataRecord.float(left)
        @right = MetadataRecord.float(right)
        @top = MetadataRecord.float(top)
        @bottom = MetadataRecord.float(bottom)
        @header = MetadataRecord.float(header)
        @footer = MetadataRecord.float(footer)
        freeze
      end
    end

    # Worksheet header and footer (<headerFooter>).
    # @api public
    class HeaderFooter
      include MetadataRecord

      REMOVED_KEYWORDS = { scale_with_doc: "use :scale_with_document" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes(
        :odd_header, :odd_footer, :even_header, :even_footer,
        :first_header, :first_footer, :different_odd_even, :different_first,
        :scale_with_document, :align_with_margins
      )

      ATTRIBUTE_TYPES = {
        odd_header: :string, odd_footer: :string, even_header: :string, even_footer: :string,
        first_header: :string, first_footer: :string, different_odd_even: :boolean,
        different_first: :boolean, scale_with_document: :boolean, align_with_margins: :boolean
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      # Header text for odd pages.
      attr_reader :odd_header #: String?
      # Footer text for odd pages.
      attr_reader :odd_footer #: String?
      # Header text for even pages.
      attr_reader :even_header #: String?
      # Footer text for even pages.
      attr_reader :even_footer #: String?
      # Header text for the first page.
      attr_reader :first_header #: String?
      # Footer text for the first page.
      attr_reader :first_footer #: String?

      #: (?odd_header: String?, ?odd_footer: String?, ?even_header: String?, ?even_footer: String?, ?first_header: String?, ?first_footer: String?, ?different_odd_even: bool?, ?different_first: bool?, ?scale_with_document: bool?, ?align_with_margins: bool?) -> void
      def initialize(odd_header: nil, odd_footer: nil, even_header: nil, even_footer: nil, first_header: nil, first_footer: nil, different_odd_even: nil, different_first: nil, scale_with_document: nil, align_with_margins: nil)
        @odd_header = odd_header
        @odd_footer = odd_footer
        @even_header = even_header
        @even_footer = even_footer
        @first_header = first_header
        @first_footer = first_footer
        @different_odd_even = different_odd_even
        @different_first = different_first
        @scale_with_document = scale_with_document
        @align_with_margins = align_with_margins
        freeze
      end

      # Returns whether different first page header/footer is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def different_first?
        @different_first ? true : false
      end

      # Returns whether different odd and even page header/footer is enabled.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def different_odd_even?
        @different_odd_even ? true : false
      end

      # Returns whether header and footer scale with document (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def scale_with_document?
        @scale_with_document.nil? || @scale_with_document ? true : false
      end

      # Returns whether header and footer align with page margins (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def align_with_margins?
        @align_with_margins.nil? || @align_with_margins ? true : false
      end
    end

    # Worksheet print options (<printOptions>).
    # @api public
    class PrintOptions
      include MetadataRecord

      value_attributes :grid_lines, :grid_lines_set, :headings, :horizontal_centered, :vertical_centered

      ATTRIBUTE_TYPES = {
        grid_lines: :boolean, grid_lines_set: :boolean, headings: :boolean,
        horizontal_centered: :boolean, vertical_centered: :boolean
      }.freeze # :nodoc:
      private_constant :ATTRIBUTE_TYPES

      #: (?grid_lines: bool?, ?grid_lines_set: bool?, ?headings: bool?, ?horizontal_centered: bool?, ?vertical_centered: bool?) -> void
      def initialize(grid_lines: nil, grid_lines_set: nil, headings: nil, horizontal_centered: nil, vertical_centered: nil)
        @grid_lines = grid_lines
        @grid_lines_set = grid_lines_set
        @headings = headings
        @horizontal_centered = horizontal_centered
        @vertical_centered = vertical_centered
        freeze
      end

      # Returns whether grid lines are printed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def grid_lines?
        @grid_lines ? true : false
      end

      # Returns whether the grid lines setting was explicitly set (ECMA-376 default: true).
      # @return [Boolean]
      # @api public
      #: () -> bool
      def grid_lines_set?
        @grid_lines_set.nil? || @grid_lines_set ? true : false
      end

      # Returns whether row and column headings are printed.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def headings?
        @headings ? true : false
      end

      # Returns whether printing is centered horizontally.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def horizontal_centered?
        @horizontal_centered ? true : false
      end

      # Returns whether printing is centered vertically.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def vertical_centered?
        @vertical_centered ? true : false
      end
    end

    # Worksheet repeating print titles.
    # @api public
    class PrintTitles
      include MetadataRecord

      value_attributes :rows, :columns

      # Repeating row range (e.g. "1:2"), or nil.
      attr_reader :rows #: String?
      # Repeating column range (e.g. "A:B"), or nil.
      attr_reader :columns #: String?

      #: (?rows: String?, ?columns: String?) -> void
      def initialize(rows: nil, columns: nil)
        @rows = rows
        @columns = columns
        freeze
      end
    end

    # Explicit page row or column break (<brk>).
    # @api public
    class PageBreak
      include MetadataRecord

      KEY_ALIASES = { man: :manual, pt: :pivot_table }.freeze
      private_constant :KEY_ALIASES

      value_attributes :id, :max, :min, :manual, :pivot_table

      # Zero-based row or column break index.
      attr_reader :id #: Integer?
      # Maximum row or column index affected by the break.
      attr_reader :max #: Integer?
      # Minimum row or column index affected by the break.
      attr_reader :min #: Integer?

      #: (?id: Integer?, ?max: Integer?, ?min: Integer?, ?manual: (Integer | bool)?, ?pivot_table: bool?) -> void
      def initialize(id: nil, max: nil, min: nil, manual: nil, pivot_table: nil)
        @id = id
        @max = max
        @min = min
        @manual = manual
        @pivot_table = pivot_table
        freeze
      end

      # Returns whether the page break is a manual break.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def manual?
        [1, true].include?(@manual)
      end

      # Returns whether the page break is a PivotTable automatic break.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def pivot_table?
        @pivot_table ? true : false
      end
    end

    # Header or footer embedded image.
    # @api public
    class HeaderFooterImage
      include MetadataRecord

      include ImageFormat

      REMOVED_KEYWORDS = { path: "use :filename" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :position, :filename, :extension, :data, :content_type, :width, :height

      # Header/footer slot (:left_header, :center_header, :right_header, :left_footer, etc.).
      attr_reader :position #: (Symbol | String)?
      # Name of the image file, without its directory in the archive (e.g. "hf_image1.png").
      attr_reader :filename #: String?
      # Image file extension without leading dot.
      attr_reader :extension #: String?
      # Raw binary image bytes.
      attr_reader :data #: String?
      # MIME content type.
      attr_reader :content_type #: String?
      # Width in points. nil is written with the proportions of the image, in a box of 72 by 36 points.
      attr_reader :width #: Float?
      # Height in points, as `width`.
      attr_reader :height #: Float?

      # @param filename [String, nil] Name of the image file. The directory of a path is dropped.
      #: (?position: (Symbol | String)?, ?filename: String?, ?extension: String?, ?data: String?, ?content_type: String?, ?width: Numeric?, ?height: Numeric?) -> void
      def initialize(position: nil, filename: nil, extension: nil, data: nil, content_type: nil, width: nil, height: nil)
        @position = Enums.from_xml(:header_footer_position, position)
        @filename = (File.basename(filename).freeze if filename)
        @extension = extension
        @data = data
        @content_type = content_type
        @width = MetadataRecord.float(width)
        @height = MetadataRecord.float(height)
        freeze
      end
    end
  end
end
