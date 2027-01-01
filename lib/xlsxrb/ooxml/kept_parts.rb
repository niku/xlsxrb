# frozen_string_literal: true

# rbs_inline: enabled

require_relative "utils"
require_relative "xml_builder"
require_relative "xml_parser"

module Xlsxrb
  module Ooxml
    # What Xlsxrb.load keeps of the drawings, the charts, and the pivot tables of a file, so that
    # Xlsxrb.write can write each object that is not changed as it was read (ADR 0071).
    #
    # A workbook, a sheet, an image, a shape, a chart, and a pivot table that were loaded hold it in the
    # instance variable @kept, which is no attribute: it is not in ==, hash, to_h, inspect, or a pattern.
    #
    # Nothing of a file is written to a place that the file gives. The parts get the names of the writer, but
    # for a picture, whose name WorkbookWriter checks, and a relationship is kept only if it is of one of the
    # kinds below.
    #
    # @api private
    module KeptParts
      RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
      CHART_NAMESPACE = "http://schemas.openxmlformats.org/drawingml/2006/chart"
      CHART_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
      CHART_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
      # The namespaces that the writer declares on the root of a drawing.
      DRAWING_NAMESPACES = {
        "xmlns:xdr" => "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "xmlns:a" => "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r" => RELATIONSHIPS
      }.freeze
      # The namespaces of a Strict file, and the ones that a file of this library has.
      STRICT_NAMESPACES = {
        "http://purl.oclc.org/ooxml/spreadsheetml/main" => "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "http://purl.oclc.org/ooxml/officeDocument/relationships" => RELATIONSHIPS,
        "http://purl.oclc.org/ooxml/drawingml/main" => "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://purl.oclc.org/ooxml/drawingml/chart" => CHART_NAMESPACE,
        "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing" => "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
      }.freeze
      STRICT_NAMESPACE = Regexp.union(STRICT_NAMESPACES.keys.sort_by { |uri| -uri.size }).freeze
      STRICT_PREFIX = "http://purl.oclc.org/ooxml/"
      DECLARATION = /\A\s*+<\?xml\s([^?]*+)\?>\s*+/
      # What XML does not have, and the parser of this library takes: a character, or a reference to none.
      NO_XML = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|
        &(?!(?:amp|lt|gt|quot|apos|\#0*+(?:9|10|13|3[2-9]|[4-9]\d|\d{3,})|\#x0*+(?:[9aAdD]|[2-9a-fA-F]\h|\h{3,}));)/x
      # What the parser of this library reads, and the search for the relationships of a part would miss: a
      # declaration of a namespace with a reference in it, and an attribute without a space before it. The
      # second is also found in a text, so the tags are read to tell.
      SPELLED_NAMESPACE = /\sxmlns(?::[^\s=]++)?+\s*+=\s*+(?:"[^"&]*+&|'[^'&]*+&)/
      ATTACHED_ATTRIBUTE = /["'][^\s<>"'=]++\s*+=\s*+["']/
      # The attributes of a chart that its frame in the drawing holds, and not the part of the chart.
      CHART_FRAME_KEYS = %i[
        name description frame_title frame_hidden frame_macro frame_no_group published edit_as locks_with_sheet prints_with_sheet
        from_column from_row to_column to_row from_column_offset from_row_offset to_column_offset to_row_offset width_emu height_emu
      ].freeze
      # The attributes of an image and of a shape that say where it is and how large.
      PLACE_KEYS = %i[
        from_column from_row to_column to_row from_column_offset from_row_offset to_column_offset to_row_offset width_emu height_emu edit_as
      ].freeze
      private_constant :STRICT_NAMESPACES, :STRICT_NAMESPACE, :STRICT_PREFIX, :DECLARATION, :NO_XML, :SPELLED_NAMESPACE, :ATTACHED_ATTRIBUTE

      # Returns what +object+ holds of the file it was loaded from, or nil.
      #: (untyped object) -> untyped
      def self.of(object)
        object.instance_variable_get(:@kept)
      end

      # Returns a copy of +object+, a frozen value object, that holds +kept+.
      #: [T] (T object, untyped kept) -> T
      def self.keep(object, kept)
        copy = object.dup #: untyped
        copy.instance_variable_set(:@kept, kept)
        copy.freeze
      end

      # Returns the text of an XML part without its declaration, with the namespaces that a file of this
      # library has, or nil for a part that cannot be written into another file as it is: one with a
      # document type, in another version of XML or another encoding, with more than one root element, with
      # a character or a reference that XML does not have, with a name that is written in a way that the
      # search for relationships would miss, or of the Strict kind with a namespace that has no counterpart here.
      #: (String xml) -> String?
      def self.body(xml)
        return nil unless xml.valid_encoding?

        declaration = xml.match(DECLARATION)
        if declaration
          given = declaration[1].to_s
          return nil unless given.match?(/version\s*=\s*["']1\.0["']/)
          return nil if given.include?("encoding") && !given.match?(/encoding\s*=\s*["']utf-(?:8|16)["']/i)

          xml = declaration.post_match
        end
        return nil if xml.include?("<!DOCTYPE") || xml.match?(NO_XML) || xml.match?(SPELLED_NAMESPACE) || !Markup.one_root?(xml)
        return nil if xml.match?(ATTACHED_ATTRIBUTE) && Markup.each_tag(xml.b.freeze) { nil }.nil?

        if xml.include?(STRICT_PREFIX)
          xml = xml.gsub(STRICT_NAMESPACE, STRICT_NAMESPACES)
          return nil if xml.include?(STRICT_PREFIX)
        end
        xml.dup.freeze
      end

      # Returns the type of a relationship with the namespace that a file of this library has.
      #: (String? type) -> String
      def self.relationship_type(type)
        type.to_s.gsub(STRICT_NAMESPACE, STRICT_NAMESPACES)
      end

      # Reads the tags of a part that a parser has read before.
      class Markup
        TAG = %r{\G<(/?)([^\s<>"'=/]++)((?:\s++[^\s<>"'=/]++\s*+=\s*+(?:"[^"<]*+"|'[^'<]*+'))*+\s*+/?+)>}n
        ATTRIBUTE = /\G\s++([^\s<>"'=]++)\s*+=\s*+(?:"([^"]*+)"|'([^']*+)')/n
        private_constant :TAG, :ATTRIBUTE

        # An element name with its attributes: the name without its prefix, the bytes from the "<" to the
        # ">", the place after the name, and each attribute with the bytes of its value.
        class Tag
          attr_reader :name #: String
          attr_reader :first #: Integer
          attr_reader :stop #: Integer
          attr_reader :name_stop #: Integer
          attr_reader :kind #: Symbol
          attr_reader :prefix #: String

          #: (String text, String name, Symbol kind, Integer first, Integer stop, Integer name_stop) -> void
          def initialize(text, name, kind, first, stop, name_stop)
            @text = text
            @prefix, _, @name = name.rpartition(":")
            @kind = kind
            @first = first
            @stop = stop
            @name_stop = name_stop
          end

          # Returns the name, the value, and the first byte of the value of each attribute.
          #: () -> Array[[String, String, Integer]]
          def attributes
            @attributes ||= begin
              found = [] #: Array[[String, String, Integer]]
              position = 0
              while (match = @text.match(ATTRIBUTE, position))
                group = match[2] ? 2 : 3
                found << [match[1].to_s.force_encoding(Encoding::UTF_8), match[group].to_s.force_encoding(Encoding::UTF_8), @name_stop + match.begin(group).to_i]
                position = match.end(0).to_i
              end
              found
            end
          end

          #: (String name) -> String?
          def [](name)
            attributes.each { |key, value, _| return value if key == name }
            nil
          end
        end

        # Returns the tag of the root element.
        #: (String xml) -> Tag?
        def self.root(xml)
          enum_for(:each_tag, xml.b.freeze).first
        end

        # Returns whether there is one root element, which is all there is but for what comes before it. The
        # parser takes a part with two or with none. No element in the parts that are kept has the name of the root.
        #: (String xml) -> bool
        def self.one_root?(xml)
          bytes = xml.b.freeze
          tag = root(bytes) or return false
          return false unless bytes.byteslice(0, tag.first).to_s.gsub(/<!--.*?-->|<\?.*?\?>/mn, "").strip.empty?
          return bytes.byteslice(tag.stop..).to_s.strip.empty? if tag.kind == :empty

          name = [tag.prefix, tag.name].reject(&:empty?).join(":")
          bytes.byteindex("<#{name}", tag.stop).nil? && bytes.rstrip.end_with?("</#{name}>")
        end

        # Yields each tag of +bytes+. Returns their size, or nil if one of the tags cannot be read.
        #: (String bytes) { (Tag) -> void } -> Integer?
        def self.each_tag(bytes)
          position = 0
          while (position = bytes.byteindex("<", position))
            head = bytes.byteslice(position, 9).to_s
            if head.start_with?("<!--") then stop = bytes.byteindex("-->", position + 4)&.+(3)
            elsif head == "<![CDATA[" then stop = bytes.byteindex("]]>", position)&.+(3)
            elsif head.start_with?("<?") then stop = bytes.byteindex("?>", position)&.+(2)
            else
              match = bytes.match(TAG, position) or return
              stop = match.end(0).to_i
              text = match[3].to_s
              kind = if match[1] == "/" then :close
                     elsif text.end_with?("/") then :empty
                     else :open
                     end
              yield Tag.new(text, match[2].to_s, kind, position, stop, match.end(2).to_i)
            end
            return unless stop

            position = stop
          end
          bytes.bytesize
        end
      end

      # A relationship of a kept part: its id in the file, what it is to, and what is written for it. The
      # value is the text of the target of a :hyperlink, a :place, and an :image_link, the extension, the
      # bytes, and the name of an :image, the number of the object of a :chart among those of its anchor, and the
      # text of the part for the :style and the :colors of a chart.
      class Link
        attr_reader :id #: String
        attr_reader :kind #: Symbol
        attr_reader :value #: untyped

        #: (String id, Symbol kind, untyped value) -> void
        def initialize(id, kind, value)
          @id = id
          @kind = kind
          @value = value
          freeze
        end
      end

      # An anchor of a drawing with what is in it, as pieces of its text and, between them, the places of
      # the ids that are different in another drawing.
      class Anchor
        # The place of the id of an object, of the id of a relationship, or a tag that connects a line
        # with an object of the drawing, which is left out when the object is not written. An :offset and an
        # :extent are the tags that say where a picture or a shape is, beside its anchor.
        class Place
          attr_reader :kind #: Symbol
          attr_reader :value #: untyped
          attr_reader :before #: String
          attr_reader :after #: String

          #: (Symbol kind, untyped value, ?before: String, ?after: String) -> void
          def initialize(kind, value, before: "", after: "")
            @kind = kind
            @value = value
            @before = before
            @after = after
            freeze
          end
        end

        attr_reader :links #: Array[Link]
        # The numbers of the objects in the anchor.
        attr_reader :ids #: Array[Integer]
        # The numbers of the objects that the lines in the anchor are connected with.
        attr_reader :connected_ids #: Array[Integer]
        # How many images, charts, and shapes were read from the anchor.
        attr_reader :object_count #: Integer
        # What the anchor declares for a picture or a shape that is all there is in it, or nil if the object
        # cannot stand in another anchor.
        attr_reader :declarations #: Hash[String, String]?

        #: (Array[String | Place] pieces, Array[Link] links, Integer object_count, ?content: Range[Integer]?, ?declarations: Hash[String, String]?) -> void
        def initialize(pieces, links, object_count, content: nil, declarations: nil)
          @pieces = pieces.freeze
          @content = content
          @declarations = (declarations.freeze if content && object_count == 1)
          @links = links.freeze
          places = pieces.grep(Place)
          @sized = places.any? { |place| place.kind == :extent }
          @ids = places.filter_map { |place| place.value if place.kind == :object }.freeze
          @connected_ids = places.filter_map { |place| place.value if place.kind == :connection }.freeze
          @object_count = object_count
          freeze
        end

        # Returns the text of the anchor.
        #
        # @param numbers [Hash] The number that each object of the anchor is written with.
        # @param written [Hash] The numbers of the objects of the drawing.
        # @param relationship_ids [Hash] The id that each relationship is written with.
        #: (numbers: Hash[Integer, Integer], written: Hash[Integer, bool], relationship_ids: Hash[String, String]) -> String
        def to_xml(numbers:, written:, relationship_ids:)
          @pieces.map { |piece| text_of(piece, numbers, written, relationship_ids) }.join
        end

        # Returns the text of the anchor as it was read.
        #: () -> String
        def source_xml
          @pieces.map { |piece| piece.is_a?(String) ? piece : "#{piece.before}#{piece.value}#{piece.after}" }.join
        end

        # A shape whose text is that of a cell. The tag has no id, so it is in one of the pieces.
        TEXT_LINK = /(<(?:[\w.-]++:)?sp\s(?:[^<>"']|"[^"]*+"|'[^']*+')*?\stextlink\s*+=\s*+)(["'])(.*?)\2/m
        private_constant :TEXT_LINK

        # Returns the anchor with the new names of sheets that +renaming+ has, or itself if it names none of them.
        #: (Renaming renaming) -> Anchor
        def renamed(renaming)
          pieces = @pieces.map do |piece|
            next piece unless piece.is_a?(String) && piece.include?("textlink")

            piece.gsub(TEXT_LINK) { |text| renaming.attribute(Regexp.last_match(3).to_s)&.then { |link| [Regexp.last_match(1), '"', link, '"'].join } || text }
          end
          links = @links.map { |link| link.kind == :place ? Link.new(link.id, link.kind, renaming.link(link.value)) : link }
          return self if pieces == @pieces && links.map(&:value) == @links.map(&:value)

          self.class.new(pieces, links, @object_count, content: @content, declarations: @declarations)
        end

        # Returns whether what is in the anchor can stand in one for the place of +object+: a picture without a size
        # has nowhere to state the one of an object that ends at a cell.
        #: (Elements::Image | Elements::Shape object) -> bool
        def movable_to?(object)
          return false unless @declarations
          return true if @sized || !object.is_a?(Elements::Image) || (object.width_emu.nil? && object.height_emu.nil?)

          DslHelpers.one_cell_drawing?(object.deconstruct_keys(nil))
        end

        # Returns the text of what is in the anchor, for another one around it. The object has the place and
        # the size of that anchor: a picture states its size, and a shape states neither.
        #
        # @param size [Array<Integer, nil>, nil] The width and the height of a picture, or nil for an object that
        #   states no size.
        #: (size: [untyped, untyped]?, numbers: Hash[Integer, Integer], written: Hash[Integer, bool], relationship_ids: Hash[String, String]) -> String
        def content_xml(size:, numbers:, written:, relationship_ids:)
          (@pieces[@content || (0...0)] || []).map do |piece|
            next text_of(piece, numbers, written, relationship_ids) if piece.is_a?(String) || !%i[offset extent].include?(piece.kind)
            next if size.nil?

            values = piece.kind == :offset ? { "x" => 0, "y" => 0 } : { "cx" => size[0].to_i, "cy" => size[1].to_i }
            KeptParts.with_root_attributes(piece.before, values)
          end.join
        end

        private

        #: (String | Place piece, Hash[Integer, Integer] numbers, Hash[Integer, bool] written, Hash[String, String] relationship_ids) -> String?
        def text_of(piece, numbers, written, relationship_ids)
          return piece if piece.is_a?(String)

          case piece.kind
          when :relationship then relationship_ids.fetch(piece.value)
          when :offset, :extent then piece.before
          else
            number = numbers.fetch(piece.value) { piece.value if written.key?(piece.value) }
            "#{piece.before}#{number}#{piece.after}" if number
          end
        end
      end

      # Splits the text of a drawing into its anchors.
      class DrawingMarkup
        # An anchor while it is read.
        class Part
          ANCHORS = %w[twoCellAnchor oneCellAnchor absoluteAnchor].freeze
          ANCHOR_PLACES = %w[from to pos ext].freeze
          OBJECTS = %w[sp pic].freeze
          PLACE_TAGS = { "off" => :offset, "ext" => :extent }.freeze
          PLACE_ATTRIBUTES = %w[x y cx cy].freeze
          private_constant :ANCHORS, :ANCHOR_PLACES, :OBJECTS, :PLACE_TAGS, :PLACE_ATTRIBUTES

          attr_reader :relationship_ids #: Array[String]

          #: (String bytes, Markup::Tag tag, Hash[String, String] uris, String declarations) -> void
          def initialize(bytes, tag, uris, declarations)
            @bytes = bytes
            @position = tag.first
            @uris = uris
            @pieces = [] #: Array[String | Anchor::Place]
            @relationship_ids = [] #: Array[String]
            @refused = false
            @path = [] #: Array[String]
            @movable = ANCHORS.include?(tag.name) && tag.attributes.all? { |key, _, _| key == "editAs" }
            cut(tag.name_stop, tag.name_stop)
            @pieces << declarations
          end

          #: (Markup::Tag tag) -> void
          def tag(tag)
            return if place_tag?(tag) || tag.kind == :close

            attributes = tag.attributes
            attributes.each { |key, value, _| declare(key, value) if key.start_with?("xmlns:") }
            case tag.name
            # Another graphic than a chart is described in parts, or by a name, that the new file does not have.
            when "graphicData" then @refused = true unless tag["uri"] == CHART_NAMESPACE
            when "stCxn", "endCxn" then return connection(tag)
            end
            attributes.each do |key, value, first|
              if key == "id" && tag.name == "cNvPr"
                place(:object, value, first)
              elsif key == "spid"
                # The number of an object in the VML drawing of the sheet, which is not written.
                @refused = true
              elsif key.include?(":") && !key.start_with?("xmlns:", "xml:")
                reference(@uris[key[/\A[^:]*/]], value, first)
              end
            end
          end

          # Returns the pieces of the anchor, which ends before the byte +stop+, or nil if it cannot be kept.
          #: (Integer stop) -> Array[String | Anchor::Place]?
          def finish(stop)
            cut(stop, stop)
            @pieces unless @refused
          end

          # Returns the places of the pieces of the picture or the shape in the anchor, and of what follows it, or
          # nil if the anchor has something else.
          #: () -> Range[Integer]?
          def content
            first = @content_first
            first...@content_stop if @movable && first && @content_stop
          end

          private

          # Follows the elements of the anchor, to find the first one that is not its place, and the end. Returns
          # whether the tag says where the object in it is or how large.
          #: (Markup::Tag tag) -> bool
          def place_tag?(tag)
            if tag.kind == :close
              @path.pop
              if @path.empty?
                cut(tag.first, tag.first)
                @content_stop = @pieces.size
              end
              return false
            end
            if @path.size == 1 && @content_first.nil? && !ANCHOR_PLACES.include?(tag.name)
              @movable = false unless OBJECTS.include?(tag.name)
              cut(tag.first, tag.first)
              @content_first = @pieces.size
            end
            kind = PLACE_TAGS[tag.name] if @path.size == 4 && @path[2] == "spPr" && @path[3] == "xfrm"
            if kind && (tag.kind != :empty || tag.attributes.any? { |key, value, _| !PLACE_ATTRIBUTES.include?(key) || !value.match?(/\A-?\d+\z/) })
              @movable = false
              kind = nil
            end
            @path << tag.name if tag.kind == :open
            return false unless kind

            cut(tag.first, tag.stop)
            @pieces << Anchor::Place.new(kind, nil, before: slice(tag.first, tag.stop))
            true
          end

          # A prefix that stands for two namespaces would have to be looked up by its place. An attribute without
          # a prefix is in no namespace, so the default namespace can change.
          #: (String key, String uri) -> void
          def declare(key, uri)
            @refused = true unless (@uris[key.delete_prefix("xmlns:")] ||= uri) == uri
          end

          #: (String? uri, String value, Integer first) -> void
          def reference(uri, value, first)
            return @refused = true if uri.nil?
            return unless uri == RELATIONSHIPS
            return @refused = true if value.empty? || value.include?("&")

            @relationship_ids << value
            cut(first, first + value.bytesize)
            @pieces << Anchor::Place.new(:relationship, value.freeze)
          end

          #: (Symbol kind, String value, Integer first) -> void
          def place(kind, value, first)
            return @refused = true unless value.match?(/\A\d{1,10}\z/)

            cut(first, first + value.bytesize)
            @pieces << Anchor::Place.new(kind, value.to_i)
          end

          #: (Markup::Tag tag) -> void
          def connection(tag)
            _, id, first = tag.attributes.find { |key, _, _| key == "id" }
            return @refused = true unless tag.kind == :empty && id && first && id.match?(/\A\d{1,10}\z/)

            cut(tag.first, tag.stop)
            @pieces << Anchor::Place.new(:connection, id.to_i, before: slice(tag.first, first), after: slice(first + id.bytesize, tag.stop))
          end

          # Takes the text up to the byte +first+, and goes on at the byte +stop+.
          #: (Integer first, Integer stop) -> void
          def cut(first, stop)
            @pieces << slice(@position, first)
            @position = stop
          end

          #: (Integer first, Integer stop) -> String
          def slice(first, stop)
            @bytes.byteslice(first, stop - first).to_s.force_encoding(Encoding::UTF_8).freeze
          end
        end
        private_constant :Part

        # Returns the pieces of each child of the root with the ids of its relationships, the places of the pieces
        # of an object that can stand in another anchor, and what the root declares for it, or nil in the
        # place of one that cannot be kept. Returns nil for a drawing that cannot be read this way.
        #: (String xml) -> Array[[Array[String | Anchor::Place], Array[String], Range[Integer]?, Hash[String, String]?]?]?
        def self.parts(xml)
          bytes = xml.b.freeze
          parts = [] #: Array[[Array[String | Anchor::Place], Array[String], Range[Integer]?, Hash[String, String]?]?]
          declarations = [] #: Array[[String, String]]
          movable = nil #: Hash[String, String]?
          # What the declarations of the root add to the anchors is limited to the size of the drawing.
          room = [bytes.bytesize, MIN_DECLARATIONS_SIZE].max
          uris = {} #: Hash[String, String]
          root = nil #: Markup::Tag?
          part = nil #: Part?
          depth = 0
          Markup.each_tag(bytes) do |tag|
            depth -= 1 if tag.kind == :close
            if root.nil?
              root = tag
              tag.attributes.each { |key, value, _| uris[key.delete_prefix("xmlns:")] = value if key.start_with?("xmlns:") }
              declarations = declarations_of(tag)
              movable = declared_values(tag, declarations)
            elsif depth == 1 && tag.kind != :close
              inherited = missing_declarations(declarations, tag)
              room -= inherited.bytesize
              return nil if room.negative?

              part = Part.new(bytes, tag, uris.dup, inherited)
            end
            part&.tag(tag)
            depth += 1 if tag.kind == :open
            next unless part && depth == 1

            pieces = part.finish(tag.stop)
            parts << (pieces && [pieces, part.relationship_ids, (part.content if movable), movable])
            part = nil
          end
          # The root is still open when a tag in it cannot be read.
          parts if depth.zero?
        end

        # Returns what the root declares for the elements in it, beyond the namespaces that the writer
        # declares: the name of each attribute with the text of the attribute.
        #: (Markup::Tag root) -> Array[[String, String]]
        def self.declarations_of(root)
          root.attributes.filter_map do |key, value, _|
            next unless key == "xmlns" || key.start_with?("xmlns:") || key.end_with?(":Ignorable")
            next if DRAWING_NAMESPACES[key] == value

            # The value is written as it was, in quotes that it does not have.
            quote = value.include?('"') ? "'" : '"'
            [key, [" ", key, "=", quote, value, quote].join]
          end
        end

        # Returns the values of +declarations+ of the root by their names, for an anchor that the writer makes, or
        # nil if they stand in the way of its own names.
        #: (Markup::Tag root, Array[[String, String]] declarations) -> Hash[String, String]?
        def self.declared_values(root, declarations)
          values = declarations.to_h { |key, _| [key, root[key].to_s.freeze] }
          values unless values.keys.intersect?(DRAWING_NAMESPACES.keys) || values.any? { |_, value| value.match?(/[&\t\r\n]/) }
        end

        # Returns the declarations of the root that +tag+ does not have itself.
        #: (Array[[String, String]] declarations, Markup::Tag tag) -> String
        def self.missing_declarations(declarations, tag)
          own = tag.attributes.to_h { |key, _, _| [key, true] }
          declarations.reject { |key, _| own.key?(key) }.map(&:last).join.freeze
        end
        MIN_DECLARATIONS_SIZE = 65_536
        private_class_method :declarations_of, :declared_values, :missing_declarations
        private_constant :MIN_DECLARATIONS_SIZE
      end

      # Counts what the listeners have read when an element below the root of a drawing ends.
      class DrawingPlaces
        attr_reader :counts #: Array[Array[Integer]]

        #: (*Proc sizes) -> void
        def initialize(*sizes)
          @sizes = sizes
          @counts = []
          @depth = 0
        end

        #: (String? uri, String local_name, String qname, Hash[String, String] attributes) -> void
        def start_element(_uri, _local_name, _qname, _attributes)
          @depth += 1
        end

        #: (String text) -> void
        def characters(_text); end

        #: (String? uri, String local_name, String qname) -> void
        def end_element(_uri, _local_name, _qname)
          @depth -= 1
          @counts << @sizes.map(&:call) if @depth == 1
        end
      end

      # What a loaded workbook holds: what its objects are recognized by, and what their parts refer to.
      class WorkbookSource
        attr_reader :file #: Object

        #: (Object file, Elements::Workbook workbook, ?sheets: Array[Elements::Worksheet], ?styles: Elements::Styles) -> void
        def initialize(file, workbook, sheets: workbook.sheets, styles: workbook.styles)
          @file = file
          # The rows are not held here, so that those of a changed sheet are not kept in memory.
          @rows = sheets.to_h { |sheet| [sheet.name, sheet.rows.object_id] }.freeze
          @styles = styles
          freeze
        end

        # Returns what +changed+ holds, which is +original+ with new names of its sheets in the formulas. The
        # rows that are those of the file but for these names have the values that the parts were made from.
        #: (Elements::Workbook original, Elements::Workbook changed) -> WorkbookSource
        def renamed(original, changed)
          held = changed.sheets.select.with_index { |_, index| rows?(original.sheets[index]) }
          self.class.new(@file, changed, sheets: held, styles: @styles)
        end

        # Returns whether +sheet+ has the rows that the sheet of its name was loaded with.
        #: (untyped sheet) -> bool
        def rows?(sheet)
          @rows[sheet.name] == sheet.rows.object_id
        end

        # Returns whether +styles+ are those of the file.
        #: (untyped styles) -> bool
        def styles?(styles)
          styles.equal?(@styles)
        end

        # Returns whether the numbers of the differential formats and of the number formats, which the
        # parts of a pivot table use, stand for what they did.
        #: (Elements::Styles styles) -> bool
        def formats?(styles)
          return true if styles?(styles)

          formats = @styles.differential_formats
          styles.differential_formats.first(formats.size) == formats && @styles.number_formats.all? { |id, code| styles.number_formats[id] == code }
        end

        #: (Elements::Workbook original, Elements::Workbook changed) -> Elements::Workbook
        def carry(_original, changed)
          KeptParts.keep(changed, self)
        end
      end

      # What a loaded sheet holds of its drawing: the anchors without an image, a chart, or a shape, such
      # as those of a line that connects two shapes, each with its place among the anchors.
      class DrawingSource
        attr_reader :file #: Object
        attr_reader :others #: Array[[Integer, Anchor]]

        #: (Object file, Array[[Integer, Anchor]] others) -> void
        def initialize(file, others)
          @file = file
          @others = others.each(&:freeze).freeze
          freeze
        end

        #: (Renaming renaming) -> DrawingSource
        def renamed(renaming)
          others = @others.map { |place, anchor| [place, renaming.part(anchor)] } #: Array[[Integer, Anchor]]
          others == @others ? self : self.class.new(@file, others)
        end

        #: (Elements::Worksheet original, Elements::Worksheet changed) -> Elements::Worksheet
        def carry(_original, changed)
          KeptParts.keep(changed, self)
        end
      end

      # What a loaded image, chart, or shape holds: its anchor with its place in the drawing and its
      # place among the objects of the anchor, and the part of a chart.
      class ObjectSource
        attr_reader :drawing #: DrawingSource
        # The number of the anchor in the drawing.
        attr_reader :place #: Integer
        # The number of the object in the anchor: the images are before the shapes, and those before the charts.
        attr_reader :member #: Integer
        attr_reader :id #: Integer?
        attr_reader :anchor #: Anchor?
        attr_reader :part #: ChartPart?
        # Whether the object of the anchor has another place than the anchor.
        attr_reader :moved #: bool
        # Whether the object was the only one read from its anchor.
        attr_reader :alone #: bool

        #: (drawing: DrawingSource, place: Integer, member: Integer, id: Integer?, anchor: Anchor?, ?part: ChartPart?, ?moved: bool, ?alone: bool) -> void
        def initialize(drawing:, place:, member:, id:, anchor:, part: nil, moved: false, alone: false)
          @drawing = drawing
          @place = place
          @member = member
          @id = id
          @anchor = anchor
          @part = part
          @moved = moved
          @alone = alone
          freeze
        end

        #: () -> Object
        def file = @drawing.file

        #: (Renaming renaming) -> ObjectSource
        def renamed(renaming)
          drawing = renaming.part(@drawing)
          anchor = renaming.part(@anchor)
          part = renaming.part(@part)
          return self if [drawing, anchor, part].zip([@drawing, @anchor, @part]).all? { |new, old| new.equal?(old) }

          self.class.new(drawing: drawing, place: @place, member: @member, id: @id, anchor: anchor, part: part, moved: @moved, alone: @alone)
        end

        # Returns +original+ if +changed+ is equal to it, and otherwise +changed+ with what still holds:
        # the anchor of a chart with a new title, the part of a chart in another place, what is in the anchor of a
        # picture or a shape in another place.
        #: (untyped original, untyped changed) -> untyped
        def carry(original, changed)
          return original if changed.eql?(original)

          framed = false
          content = false
          if original.is_a?(Elements::Chart)
            before = original.to_h
            after = changed.to_h
            framed = before.slice(*CHART_FRAME_KEYS) == after.slice(*CHART_FRAME_KEYS)
            content = before.except(*CHART_FRAME_KEYS) == after.except(*CHART_FRAME_KEYS)
          elsif @anchor&.movable_to?(changed)
            framed = moved = original.deconstruct_keys(nil).except(*PLACE_KEYS) == changed.deconstruct_keys(nil).except(*PLACE_KEYS)
          end
          source = self.class.new(drawing: @drawing, place: @place, member: @member, id: @id, anchor: (@anchor if framed), part: (@part if content), moved: moved || false, alone: @alone)
          KeptParts.keep(changed, source)
        end
      end

      # The part of a chart, with the relationships that are written with it.
      class ChartPart
        attr_reader :xml #: String
        attr_reader :links #: Array[Link]

        #: (String xml, Array[Link] links) -> void
        def initialize(xml, links)
          @xml = xml
          @links = links.freeze
          freeze
        end

        REFERENCE = %r{(<((?:[\w.-]++:)?)f(?:\s[^<>]*+)?>([^<]++)</\2f>\s*+)<\2(num|str|multiLvlStr)Cache>(.*?)</\2\4Cache>}m
        POINT = %r{<((?:[\w.-]++:)?)pt\s[^<>]*?\bidx\s*+=\s*+["'](\d++)["'][^<>]*+>\s*+<\1v>([^<]*+)</\1v>}
        FORMAT_CODE = %r{<((?:[\w.-]++:)?)formatCode>[^<]*+</\1formatCode>}
        # The elements that hold references, those of the extensions too, and the pivot table that the chart shows.
        FORMULA = %r{(<((?:[\w.-]++:)?)(f|sqref)(?:\s[^<>]*+)?>)([^<]++)(?=</\2\3>)}
        BAND_FORMAT = /<(?:[\w.-]++:)?bandFmt[\s>]/
        # The values of a series up to the end of their formula, and the ones that have numbers.
        SERIES_FORMULA = %r{<((?:[\w.-]++:)?)val(?:\s[^<>]*+)?>\s*+<\1numRef(?:\s[^<>]*+)?>\s*+<\1f(?:\s[^<>]*+)?>[^<]*+</\1f\s*+>\s*+(?=</\1numRef[\s>]|<\1extLst[\s/>])}
        SERIES_NUMBERS = %r{<((?:[\w.-]++:)?)val(?:\s[^<>]*+)?>\s*+<\1num(?:Lit[\s>]|Ref(?:\s[^<>]*+)?>\s*+<\1f(?:\s[^<>]*+)?>[^<]*+</\1f\s*+>\s*+<\1numCache[\s>])}
        PIVOT_SOURCE = /(<(?:[\w.-]++:)?pivotSource(?:\s[^<>]*+)?>\s*+<(?:[\w.-]++:)?name>)([^<]*+)(?=<)/
        private_constant :REFERENCE, :POINT, :FORMAT_CODE, :FORMULA, :BAND_FORMAT, :SERIES_FORMULA, :SERIES_NUMBERS, :PIVOT_SOURCE

        #: (Renaming renaming) -> ChartPart
        def renamed(renaming)
          xml = @xml.gsub(FORMULA) { |text| renaming.text(Regexp.last_match(4).to_s)&.then { |formula| "#{Regexp.last_match(1)}#{formula}" } || text }
          xml = xml.sub(PIVOT_SOURCE) { |text| renaming.pivot_table(Regexp.last_match(2).to_s)&.then { |name| "#{Regexp.last_match(1)}#{name}" } || text }
          xml == @xml ? self : self.class.new(xml, @links)
        end

        # Returns the text of the part with the values that the cells have now. The part holds a copy of the
        # values of the cells it names. The block returns how many cells a reference names, with the value of
        # each, or nil for a reference that is not to a changed sheet.
        #: () { (String) -> [Integer, Array[[Integer, untyped]]]? } -> String
        def with_values
          @xml.gsub(REFERENCE) do |text|
            match = Regexp.last_match #: MatchData
            count, values = yield XmlBuilder.unescape(match[3].to_s)
            next text unless count && values

            # Excel reads the labels of several levels again from the cells when it has none.
            next match[1].to_s.rstrip if match[4] == "multiLvlStr"

            numbers = match[4] == "num"
            points = values.select { |_, value| numbers ? value.is_a?(Numeric) : value }
            held = match[5].to_s.scan(POINT).to_h { |_, index, value| [index.to_i, value_of(XmlBuilder.unescape(value), numbers)] }
            next text if held == points.to_h { |index, value| [index, value_of(value.to_s, numbers)] }

            [match[1], cache(match[2].to_s, match[4].to_s, match[5].to_s[FORMAT_CODE], count, points)].join
          end
        end

        # Returns +xml+, the text of the part of a chart, with an empty cache for the values of each series if it has
        # band formats and no series with numbers. Excel quits when it opens such a file.
        #: (String xml) -> String
        def self.with_series_cache(xml)
          return xml if !xml.match?(BAND_FORMAT) || xml.match?(SERIES_NUMBERS)

          xml.gsub(SERIES_FORMULA) { |text| %(#{text}<#{Regexp.last_match(1)}numCache><#{Regexp.last_match(1)}ptCount val="0"/></#{Regexp.last_match(1)}numCache>) }
        end

        private

        #: (String text, bool number) -> (String | Float)
        def value_of(text, number)
          number ? text.to_f : text
        end

        #: (String prefix, String kind, String? format_code, Integer count, Array[[Integer, untyped]] points) -> String
        def cache(prefix, kind, format_code, count, points)
          XmlBuilder.build do |xml|
            xml.tag("#{prefix}#{kind}Cache") do
              xml.raw(format_code) if format_code
              xml.empty_tag("#{prefix}ptCount", { val: count })
              points.each do |index, value|
                xml.tag("#{prefix}pt", { idx: index }) { xml.text_tag("#{prefix}v", value.to_s) }
              end
            end
          end
        end
      end

      # Returns the name of the pivot table that a chart shows, as "[Book.xlsx]Sheet!Name", or nil.
      #: (String xml) -> String?
      def self.pivot_source_name(xml)
        return unless xml.include?("pivotSource")

        XmlBuilder.unescape(xml[/<(?:[\w.-]++:)?pivotSource(?:\s[^<>]*+)?>\s*+<(?:[\w.-]++:)?name>([^<]*+)</, 1].to_s)
      end

      # The parts of the cache of a pivot table, which several pivot tables can share.
      class PivotCachePart
        attr_reader :xml #: String
        attr_reader :records #: String?
        attr_reader :records_id #: String?
        # The sheet of the source, or nil if the part does not state it.
        attr_reader :source_sheet #: String?

        #: (String xml, records: String?, records_id: String?, source_sheet: String?) -> void
        def initialize(xml, records:, records_id:, source_sheet:)
          @xml = xml
          @records = records
          @records_id = records_id
          @source_sheet = source_sheet&.dup&.freeze
          freeze
        end

        #: (Renaming renaming) -> PivotCachePart
        def renamed(renaming)
          name = @source_sheet && renaming.name(@source_sheet) or return self
          tag = Markup.enum_for(:each_tag, @xml.b.freeze).find { |found| found.name == "worksheetSource" } or return self

          self.class.new(KeptParts.with_attributes(@xml, tag, { "sheet" => name }), records: @records, records_id: @records_id, source_sheet: name)
        end
      end

      # What a loaded pivot table holds.
      class PivotSource
        attr_reader :file #: Object
        attr_reader :xml #: String
        attr_reader :cache #: PivotCachePart

        #: (Object file, String xml, PivotCachePart cache) -> void
        def initialize(file, xml, cache)
          @file = file
          @xml = xml
          @cache = cache
          freeze
        end

        #: (Renaming renaming) -> PivotSource
        def renamed(renaming)
          cache = renaming.part(@cache)
          cache.equal?(@cache) ? self : self.class.new(@file, @xml, cache)
        end

        # Returns whether the pivot table names a differential format or a number format of the workbook.
        #: () -> bool
        def formats?
          [@xml, @cache.xml].any? { |xml| xml.match?(WORKBOOK_FORMAT) }
        end

        WORKBOOK_FORMAT = /\s(?:dxfId|numFmtId\s*+=\s*+["'](?!\d{1,2}["']|1[0-5]\d["']))/
        private_constant :WORKBOOK_FORMAT

        #: (Elements::PivotTable original, Elements::PivotTable changed) -> Elements::PivotTable
        def carry(original, changed)
          changed.eql?(original) ? original : changed
        end
      end

      # Gives sheets new names in what is kept of a loaded workbook. A part that several objects share is one
      # part afterwards too.
      class Renaming
        #: () { (String) -> String? } -> void
        def initialize(&name)
          @name = name
          @parts = {}.compare_by_identity #: Hash[untyped, untyped]
        end

        # Returns the new name of the sheet that +name+ stands for, or nil if it keeps its name.
        #: (String name) -> String?
        def name(name) = @name.call(name)

        # Returns the part with the new names, or the one that is given if it names none of the sheets.
        #: (untyped part) -> untyped
        def part(part)
          part && @parts.fetch(part) { @parts[part] = part.renamed(self) }
        end

        # Returns +changed+, which is +original+ with new names in its attributes, with what +original+ keeps.
        #: (Elements::Worksheet original, Elements::Worksheet changed) -> Elements::Worksheet
        def sheet(original, changed)
          lists = %i[images charts shapes pivot_tables].to_h { |key| [key, objects(original.public_send(key), changed.public_send(key))] }
          lists.reject! { |key, list| list.equal?(changed.public_send(key)) }
          changed = changed.with(**lists) unless lists.empty?
          object(original, changed)
        end

        # Returns the text of a formula in XML with the new names, or nil if it has none of the sheets.
        #: (String xml) -> String?
        def text(xml)
          given = formula(xml)
          XmlBuilder.escape(given) if given
        end

        # Returns what {text} does for the value of an attribute.
        #: (String xml) -> String?
        def attribute(xml)
          given = formula(xml)
          XmlBuilder.escape_attribute(given) if given
        end

        # Returns the target of a link to a place in the workbook with the new names.
        #: (String target) -> String
        def link(target)
          SheetReferences.renamed(target.delete_prefix("#"), &@name).then { |place| "##{place}" }.freeze
        end

        # Returns the name of a pivot table in XML, "[Book.xlsx]Sheet!Name", with the new name of its sheet, or nil.
        #: (String xml) -> String?
        def pivot_table(xml)
          book, bracket, place = XmlBuilder.unescape(xml).rpartition("]")
          given = SheetReferences.renamed_place(place, &@name)
          XmlBuilder.escape([book, bracket, given].join) unless given.equal?(place)
        end

        private

        #: (String xml) -> String?
        def formula(xml)
          text = XmlBuilder.unescape(xml)
          given = SheetReferences.renamed(text, &@name)
          given unless given.equal?(text)
        end

        #: (Array[untyped] originals, Array[untyped] changed) -> Array[untyped]
        def objects(originals, changed)
          list = originals.zip(changed).map { |original, object| object(original, object) }
          list.zip(changed).all? { |new, old| new.equal?(old) } ? changed : list
        end

        #: (untyped original, untyped changed) -> untyped
        def object(original, changed)
          source = part(KeptParts.of(original))
          source.equal?(KeptParts.of(changed)) ? changed : KeptParts.keep(changed, source)
        end
      end

      # Collects what is kept while a file is loaded.
      class Collector
        attr_reader :file #: Object

        #: (ZipReader zip_reader) -> void
        def initialize(zip_reader)
          @zip_reader = zip_reader
          @file = Object.new.freeze
          @chart_xml_parts = {} #: Hash[String, String?]
          @pivot_caches = {} #: Hash[String, PivotCachePart?]
        end

        # Returns the source of the drawing of a sheet, and one for each of its images, shapes, and charts.
        #
        # @param counts [Array<Array<Integer>>] How many images, shapes, and charts were read up to the end of each anchor.
        # @param chart_ids [Array<String>] The id of the relationship of each chart.
        # @param chart_parts [Array<ChartPart, nil>]
        #: (String xml, String path, Array[Array[Integer]] counts, Array[Hash[Symbol, untyped]] relationships, Array[String?] chart_ids, Array[ChartPart?] chart_parts) -> [DrawingSource, Array[Array[ObjectSource]]]
        def drawing(xml, path, counts, relationships, chart_ids, chart_parts)
          text = KeptParts.body(xml)
          parts = text && DrawingMarkup.parts(text)
          parts = [] unless parts && parts.size == counts.size
          entries = relationships.to_h { |entry| [entry[:id], entry] }
          before = [0, 0, 0]
          anchors = counts.each_with_index.map do |after, place|
            pieces, ids, content, declarations = parts[place]
            charts = chart_ids[before[2]...after[2]] || []
            first = after[0] - before[0] + after[1] - before[1]
            members = after.zip(before).sum { |stop, start| stop - start.to_i }
            before = after
            next [nil, members] unless pieces && ids

            links = links_of(path, entries.values_at(*ids.uniq)) { |id| charts.index(id)&.+(first) }
            [links && Anchor.new(pieces, links, members, content: content, declarations: declarations), members]
          end
          others = anchors.each_with_index.filter_map { |(anchor, members), place| [place, anchor] if anchor && members.zero? } #: Array[[Integer, Anchor]]
          drawing = DrawingSource.new(@file, others)
          [drawing, object_sources(drawing, anchors, counts, chart_parts)]
        end

        # Returns what is kept of the part of a chart, or nil if its attributes have to give the new one.
        #: (String path, String xml) -> ChartPart?
        def chart(path, xml)
          text = KeptParts.body(xml) or return
          links = links_of(path, relationships_of(path)) or return
          images = links.filter_map { |link| link.id if %i[image image_link].include?(link.kind) }
          return unless (relationship_ids_in(text) - images).empty?
          return unless links.map(&:id).uniq.size == links.size && %i[style colors].all? { |kind| links.count { |link| link.kind == kind } < 2 }

          ChartPart.new(text, links)
        end

        # Returns what is kept of a pivot table, or nil if its attributes have to give the new one.
        #
        # @param cache [Hash] The cache as it was read, for the place of its source.
        #: (String path, String xml, String cache_path, String cache_xml, String? records_xml, Hash[Symbol, untyped] cache) -> PivotSource?
        def pivot_table(path, xml, cache_path, cache_xml, records_xml, cache)
          text = KeptParts.body(xml) or return
          return unless relationships_of(path).size == 1 && relationship_ids_in(text).empty? && KeptParts.root_attribute(text, "cacheId")

          part = @pivot_caches.fetch(cache_path) { @pivot_caches[cache_path] = pivot_cache(cache_path, cache_xml, records_xml, cache) } or return
          PivotSource.new(@file, text, part)
        end

        # Returns the relationships of a part. One to something outside the file has the key :external.
        #: (String path) -> Array[Hash[Symbol, untyped]]
        def relationships_of(path)
          RelationshipsParser.parse_with_modes(@zip_reader.read_entry(path.sub(%r{([^/]+)\z}, '_rels/\1.rels')))
        end

        private

        #: (DrawingSource drawing, Array[[Anchor?, Integer]] anchors, Array[Array[Integer]] counts, Array[ChartPart?] chart_parts) -> Array[Array[ObjectSource]]
        def object_sources(drawing, anchors, counts, chart_parts)
          sources = [[], [], []] #: Array[Array[ObjectSource]]
          before = [0, 0, 0]
          counts.each_with_index do |after, place|
            anchor, members = anchors.fetch(place)
            id = anchor.ids.first if anchor && members == 1
            member = 0
            after.each_with_index do |stop, kind|
              (before.fetch(kind)...stop).each do |index|
                sources.fetch(kind) << ObjectSource.new(drawing: drawing, place: place, member: member, id: id, anchor: anchor, part: (chart_parts[index] if kind == 2), alone: members == 1)
                member += 1
              end
            end
            before = after
          end
          sources
        end

        # A cache with a source outside the workbook refers to a connection or to a part that is not written.
        #: (String path, String xml, String? records_xml, Hash[Symbol, untyped] cache) -> PivotCachePart?
        def pivot_cache(path, xml, records_xml, cache)
          text = KeptParts.body(xml) or return
          relationships = relationships_of(path)
          ids = relationship_ids_in(text)
          return unless pivot_source_in_workbook?(text)
          return unless ids == relationships.map { |entry| entry[:id] } && relationships.size < 2 && relationships.none? { |entry| entry[:external] }

          records = records_xml && KeptParts.body(records_xml)
          return unless ids.empty? || (records && relationship_ids_in(records).empty?)

          PivotCachePart.new(text, records: records, records_id: ids.first&.freeze, source_sheet: cache[:source_sheet])
        end

        #: (String xml) -> bool
        def pivot_source_in_workbook?(xml)
          Markup.each_tag(xml.b.freeze) do |tag|
            return tag["type"] == "worksheet" && tag["connectionId"].to_s.delete("0").empty? if tag.name == "cacheSource"
          end
          false
        end

        # Returns the links for the relationships of a part, or nil if one of them is missing or of a kind that
        # is not kept. For a drawing, the block gives the number of the chart with an id.
        #: (String path, Array[Hash[Symbol, untyped]?] entries) ?{ (String) -> Integer? } -> Array[Link]?
        def links_of(path, entries)
          entries.map do |entry|
            return nil unless entry

            id = entry[:id].dup.freeze
            target = entry[:target].dup.freeze
            kind, value = case KeptParts.relationship_type(entry[:type])
                          when "#{RELATIONSHIPS}/image" then entry[:external] ? [:image_link, target] : [:image, image(path, target)]
                          when "#{RELATIONSHIPS}/hyperlink" then hyperlink(target, entry[:external])
                          when "#{RELATIONSHIPS}/chart" then [:chart, (yield id if block_given? && !entry[:external])]
                          when CHART_STYLE then [:style, (chart_xml_part(path, target) unless block_given? || entry[:external])]
                          when CHART_COLORS then [:colors, (chart_xml_part(path, target) unless block_given? || entry[:external])]
                          end
            return nil if value.nil?

            Link.new(id, kind, value)
          end
        end

        # A link inside the workbook has the place in its target. Any other target of a relationship that is
        # not external is a part.
        #: (String target, bool? external) -> [Symbol, String]?
        def hyperlink(target, external)
          if external then [:hyperlink, target]
          elsif target.start_with?("#") then [:place, target]
          end
        end

        # Returns the extension, the bytes, and the name of a picture, or nil for a part that is no picture.
        #: (String path, String target) -> Array[String]?
        def image(path, target)
          media = Xlsxrb.send(:resolve_relative_path, File.dirname(path), target)
          extension = File.extname(media).delete_prefix(".").downcase
          return unless Elements::Image::MIME_TYPES.key?(extension)

          data = @zip_reader.read_shared_entry(media)
          [extension.freeze, data, File.basename(media).freeze].freeze if data
        end

        # Returns the text of the style or the colors of a chart. The charts of a file mostly have the same.
        #: (String path, String target) -> String?
        def chart_xml_part(path, target)
          name = Xlsxrb.send(:resolve_relative_path, File.dirname(path), target)
          xml = @zip_reader.read_entry(name)
          return if xml.nil? || relationships_of(name).any?

          @chart_xml_parts.fetch(xml) { @chart_xml_parts[xml] = checked_part(xml) }
        end

        # Nothing else reads these parts, so whether they are XML is checked here.
        #: (String xml) -> String?
        def checked_part(xml)
          XmlParser.parse_listeners(xml, [DrawingPlaces.new])
          text = KeptParts.body(xml)
          text if text && relationship_ids_in(text).empty?
        rescue Xlsxrb::ParseError
          nil
        end

        # Returns the ids that attributes of a part name.
        #: (String text) -> Array[String]
        def relationship_ids_in(text)
          prefixes = text.scan(/\sxmlns:([^\s=<>"']++)\s*+=\s*+["']#{Regexp.escape(RELATIONSHIPS)}["']/o).flatten
          text.scan(/\s(?:#{Regexp.union(prefixes)}):[^\s=<>"']++\s*+=\s*+["']([^"']*+)["']/).flatten
        end
      end

      # Returns the value of an attribute of the first element of a part.
      #: (String xml, String name) -> String?
      def self.root_attribute(xml, name)
        Markup.root(xml)&.[](name)
      end

      # Returns +xml+ with other values, which are numbers, of attributes of its first element.
      #: (String xml, Hash[String, Integer] values) -> String
      def self.with_root_attributes(xml, values)
        tag = Markup.root(xml)
        tag ? with_attributes(xml, tag, values) : xml
      end

      # Returns +xml+ with other values of attributes of +tag+, which is one of its tags.
      #: (String xml, Markup::Tag tag, Hash[String, Integer | String] values) -> String
      def self.with_attributes(xml, tag, values)
        bytes = xml.b
        edits = values.map do |name, given|
          text = XmlBuilder.escape_attribute(given)
          _, value, first = tag.attributes.find { |key, _, _| key == name }
          value && first ? [first, value.bytesize, text] : [tag.name_stop, 0, [" ", name, '="', text, '"'].join]
        end
        edits.sort_by { |first, _, _| -first }.each { |first, size, text| bytes[first, size] = text.b }
        bytes.force_encoding(Encoding::UTF_8)
      end

      # Returns what the drawing of +sheet+ is written from, in its order: a Hash with the :kind and
      # the :index for each image, chart, and shape, and one with the :anchor for each anchor that is
      # written as it was read. An object in another place than its anchor is the :moved one. The objects of a
      # kind that were alone in their anchors share the places of these anchors in the order of their list.
      #: (Elements::Worksheet sheet, WorkbookSource workbook) -> Array[Hash[Symbol, untyped]]
      def self.drawing_entries(sheet, workbook)
        drawing = of(sheet)
        drawing = nil unless drawing&.file.equal?(workbook.file)
        kinds = { pic: sheet.images, chart: sheet.charts, sp: sheet.shapes } #: Hash[Symbol, Array[untyped]]
        objects = kinds.flat_map do |kind, list|
          entries = list.each_with_index.map do |object, index|
            source = of(object)
            source = nil unless source&.file.equal?(workbook.file)
            { kind: kind, index: index, source: source, id: source&.id, part: source&.part, place: (source.place if source && source.drawing.equal?(drawing)) }
          end
          movable = entries.select { |entry| entry[:place] && entry[:source].alone }
          movable.zip(movable.map { |entry| entry[:place] }.sort) { |entry, place| entry[:place] = place }
          entries
        end

        entries = with_whole_anchors(objects)
        drawing&.others&.each { |place, anchor| entries << { kind: :kept, anchor: anchor, place: place } }
        entries.each_with_index.sort_by { |entry, index| [entry[:place] || Float::INFINITY, index] }.map(&:first)
      end

      # Returns what each pivot table of +sheet+ is written from, with nil for one that is written from its
      # attributes.
      #: (Elements::Worksheet sheet, WorkbookSource workbook, Elements::Styles styles) -> Array[PivotSource?]
      def self.pivot_sources(sheet, workbook, styles)
        sheet.pivot_tables.map do |pivot_table|
          source = of(pivot_table)
          source if source && source.file.equal?(workbook.file) && (workbook.formats?(styles) || !source.formats?)
        end
      end

      # Puts an entry with the anchor in the place of the objects that are all there is in it.
      #: (Array[Hash[Symbol, untyped]] objects) -> Array[Hash[Symbol, untyped]]
      def self.with_whole_anchors(objects)
        shared = {} #: Hash[Anchor, Array[Hash[Symbol, untyped]]]
        objects.each do |entry|
          anchor = entry[:source]&.anchor
          (shared[anchor] ||= []) << entry if anchor
        end
        shared.select! { |anchor, members| members.map { |entry| entry[:source].member }.sort == (0...anchor.object_count).to_a }
        objects.filter_map do |entry|
          anchor = entry[:source]&.anchor or next entry
          next kept_entry(anchor, [entry]) if anchor.object_count == 1

          members = shared[anchor] or next entry
          kept_entry(anchor, members.sort_by { |member| member[:source].member }) if members.first.equal?(entry)
        end
      end
      private_class_method :with_whole_anchors

      #: (Anchor anchor, Array[Hash[Symbol, untyped]] members) -> Hash[Symbol, untyped]
      def self.kept_entry(anchor, members)
        { kind: :kept, anchor: anchor, objects: members, place: members.first&.fetch(:place), moved: (members.first if members.first&.fetch(:source)&.moved) }
      end
      private_class_method :kept_entry
    end
  end
end
