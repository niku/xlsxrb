# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Elements
    # Cell comment or note (<comment>).
    #
    # +anchor+ places the comment box: the eight integers of the VML note's <x:Anchor>, that is
    # the left column, x offset, top row, y offset, right column, x offset, bottom row, and
    # y offset (0-based columns and rows, offsets in points). Without it, the box is placed
    # next to the cell.
    # @api public
    class Comment
      include MetadataRecord

      KEY_ALIASES = { anchor: :from_column }.freeze
      private_constant :KEY_ALIASES
      # A file has the offsets of a comment box in pixels, of which there are 96 to an inch.
      POINTS_PER_PIXEL = 0.75
      private_constant :POINTS_PER_PIXEL

      value_attributes(
        :ref, :text, :author, :author_id, :visible,
        :from_column, :from_column_offset, :from_row, :from_row_offset,
        :to_column, :to_column_offset, :to_row, :to_row_offset
      )

      # Target cell coordinate reference (e.g. "A1").
      attr_reader :ref #: String?
      # Comment text or rich text content.
      attr_reader :text #: untyped
      # Comment author display name.
      attr_reader :author #: String?
      # Zero-based author index in `<authors>`.
      attr_reader :author_id #: Integer?
      # Starting column index of the comment box (0-based), or nil for default placement.
      attr_reader :from_column #: Integer?
      # Starting column offset in points, or nil.
      attr_reader :from_column_offset #: Float?
      # Starting row index of the comment box (0-based), or nil for default placement.
      attr_reader :from_row #: Integer?
      # Starting row offset in points, or nil.
      attr_reader :from_row_offset #: Float?
      # Ending column index of the comment box (0-based), or nil for default placement.
      attr_reader :to_column #: Integer?
      # Ending column offset in points, or nil.
      attr_reader :to_column_offset #: Float?
      # Ending row index of the comment box (0-based), or nil for default placement.
      attr_reader :to_row #: Integer?
      # Ending row offset in points, or nil.
      attr_reader :to_row_offset #: Float?

      #: (?ref: String?, ?text: untyped, ?author: String?, ?author_id: Integer?, ?visible: bool?, ?from_column: Integer?, ?from_column_offset: Numeric?, ?from_row: Integer?, ?from_row_offset: Numeric?, ?to_column: Integer?, ?to_column_offset: Numeric?, ?to_row: Integer?, ?to_row_offset: Numeric?) -> void
      def initialize(ref: nil, text: nil, author: nil, author_id: nil, visible: false,
                     from_column: nil, from_column_offset: nil, from_row: nil, from_row_offset: nil,
                     to_column: nil, to_column_offset: nil, to_row: nil, to_row_offset: nil)
        anchor_coords = [from_column, from_column_offset, from_row, from_row_offset, to_column, to_column_offset, to_row, to_row_offset]
        unless anchor_coords.all?(&:nil?)
          required = { from_column: from_column, from_row: from_row, to_column: to_column, to_row: to_row }
          required.each { |k, v| self.class.check_integer!(k, v, " when positioning a comment") }
          offsets = { from_column_offset: from_column_offset, from_row_offset: from_row_offset, to_column_offset: to_column_offset, to_row_offset: to_row_offset }
          from_column_offset, from_row_offset, to_column_offset, to_row_offset = offsets.map { |name, value| self.class.offset!(name, value || 0) }
        end

        @ref = ref
        @text = text
        @author = author
        @author_id = author_id
        @visible = visible
        @from_column = from_column
        @from_column_offset = from_column_offset
        @from_row = from_row
        @from_row_offset = from_row_offset
        @to_column = to_column
        @to_column_offset = to_column_offset
        @to_row = to_row
        @to_row_offset = to_row_offset
        freeze
      end

      # Raises ArgumentError unless the anchor coordinate +value+ is an Integer.
      #
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Symbol name, untyped value, ?String? context) -> void
      def self.check_integer!(name, value, context = nil)
        Deprecation.warn_internal("Elements::Comment.check_integer!")

        case value
        when Integer then nil
        else raise ArgumentError, "comment #{name} must be an Integer#{context}, got #{value.inspect}"
        end
      end

      # Returns the offset +value+ as a Float.
      #
      # @raise [ArgumentError] If it is no number of points.
      # @api private
      # @rbs %a{rbs:test:skip}
      #: (Symbol name, untyped value) -> Float
      def self.offset!(name, value)
        Deprecation.warn_internal("Elements::Comment.offset!")

        return value.to_f if AttributeTypes.number?(value)

        raise ArgumentError, "comment #{name} must be a number of points, got #{value.inspect}"
      end

      # Returns the box +anchor+ of a file, whose offsets are whole pixels, with its offsets in points.
      #
      # @api private
      #: (Array[Integer] anchor) -> Array[Integer | Float]
      def self.anchor_in_points(anchor)
        anchor.each_with_index.map { |number, index| index.odd? ? number * POINTS_PER_PIXEL : number }
      end

      # Returns an offset in points as that of the nearest whole pixel, which is what a file holds.
      #
      # @api private
      #: (Numeric points) -> Float
      def self.whole_pixels(points)
        (points / POINTS_PER_PIXEL).round * POINTS_PER_PIXEL
      end

      # Returns the 8-integer VML `<x:Anchor>` array when positioned, or nil. Its offsets are in pixels.
      #
      # @api private
      #: () -> Array[Integer]?
      def vml_anchor
        # The constructor sets either all eight coordinates or none.
        anchor = [@from_column, @from_column_offset, @from_row, @from_row_offset,
                  @to_column, @to_column_offset, @to_row, @to_row_offset].compact
        anchor.each_with_index.map { |number, index| index.odd? ? (number / POINTS_PER_PIXEL).round : number.to_i } unless anchor.empty?
      end

      # Returns whether the comment is visible by default.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def visible?
        @visible ? true : false
      end

      # The anchor of a comment box without an explicit anchor: next to the cell at the
      # 0-based +column+ and +row+, two columns wide and four rows high. Next to the last cells of
      # a sheet it starts so much earlier that it ends in the sheet, as Excel opens no other file.
      # Its offsets are in pixels, as in a file.
      #
      # @param column [Integer]
      # @param row [Integer]
      # @return [Array<Integer>]
      # @api private
      #: (Integer column, Integer row) -> Array[Integer]
      def self.default_anchor(column, row)
        from_column = [column + 1, MAX_COLUMN - 3].min
        from_row = [row, MAX_ROW - 5].min
        [from_column, 15, from_row, 10, from_column + 2, 15, from_row + 4, 4]
      end

      # Returns whether the comment has no text.
      #
      # @return [Boolean]
      # @api public
      #: () -> bool
      def empty?
        text.nil? || text.empty?
      end

      # Returns the comment text as a string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        text.to_s
      end
    end

    # Threaded comment (<threadedComment>).
    # @api public
    class ThreadedComment
      include MetadataRecord

      # Old key names that readers and builders still emit next to the member they were renamed to
      # (see StrictKeywords).
      KEY_ALIASES = { dt: :created, timestamp: :created, done: :resolved, person_id: :author_id, user_id: :author_id }.freeze
      private_constant :KEY_ALIASES

      REMOVED_KEYWORDS = { created_at: "use :created" }.freeze # :nodoc:
      private_constant :REMOVED_KEYWORDS

      value_attributes :id, :ref, :text, :author, :author_id, :created, :parent_id, :resolved, :provider_id

      # Unique threaded comment identifier GUID.
      attr_reader :id #: String?
      # Target cell coordinate reference (e.g. "A1").
      attr_reader :ref #: String?
      # Comment text content.
      attr_reader :text #: String?
      # Author display name.
      attr_reader :author #: String?
      # Person identifier GUID referencing `<personList>`.
      attr_reader :author_id #: String?
      # Parent threaded comment identifier for replies.
      attr_reader :parent_id #: String?
      # Provider identifier string.
      attr_reader :provider_id #: String?

      # The time the comment was created (`dT`), in UTC, or nil for a comment without one.
      attr_reader :created #: Time?

      # @param created [Time, Date, String, nil] When the comment was created. A String is in ISO 8601: one without a time
      #   zone, as Excel writes it, is in UTC, and one with only a date is the start of that day. A value that
      #   is no time raises ArgumentError.
      #: (?id: String?, ?ref: String?, ?text: String?, ?author: String?, ?author_id: String?, ?created: untyped, ?parent_id: String?, ?resolved: bool?, ?provider_id: String?) -> void
      def initialize(
        id: nil, ref: nil, text: nil, author: nil,
        author_id: nil, created: nil,
        parent_id: nil, resolved: nil, provider_id: nil
      )
        @id = id
        @ref = ref
        @text = text
        @author = author
        @author_id = author_id
        @created = self.class.time(created)
        @parent_id = parent_id
        @resolved = resolved
        @provider_id = provider_id
        freeze
      end

      # Returns +created+ as a Time in UTC, and nil for a value that is no time.
      #
      # @api private
      #: (untyped created) -> Time?
      def self.time(created)
        time = case created
               when Time then created.getutc
               when DateTime then created.to_time.utc
               when Date then Time.utc(created.year, created.month, created.day)
               when /\A\d{4}-\d{2}-\d{2}\z/ then Time.iso8601("#{created}T00:00:00Z")
               when /T[\d:.]+\z/ then Time.iso8601("#{created}Z")
               when String then Time.iso8601(created).utc
               end
        time.freeze
      rescue ArgumentError
        nil
      end

      # Returns whether the threaded comment is resolved.
      # @return [Boolean]
      # @api public
      #: () -> bool
      def resolved?
        @resolved ? true : false
      end

      # Returns the threaded comment text as a string.
      #
      # @return [String]
      # @api public
      #: () -> String
      def to_s
        text.to_s
      end
    end
  end
end
