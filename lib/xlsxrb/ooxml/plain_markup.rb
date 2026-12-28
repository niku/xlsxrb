# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    # Rewrites the markup of a worksheet or of the shared strings to the spelling that the
    # string scanners of those parts look for: attributes in double quotes, one space before
    # each of them, no other space in a tag, no comments, and escaped text for CDATA sections.
    # XML gives both spellings the same meaning. Excel, xlsxrb, and most other writers use the
    # plain one, for which the bytes are searched and handed on as they are.
    #
    # @api private
    class PlainMarkup
      # What a tag has to contain to need the rewriting.
      HINTS = ["'", "\n", "\t", "\r", " =", "= ", " >"].map { |hint| hint.b.freeze }.freeze
      TAG_RE = %r{<(/?[^\s<>"'/=!?]++)([^<>"']*+(?:(?:"[^"<]*+"|'[^'<]*+')[^<>"']*+)*+)>}n
      WHOLE_TAG_RE = /\G<[^<>"']*+(?:(?:"[^"<]*+"|'[^'<]*+')[^<>"']*+)*+>/n
      ATTRIBUTE_RE = /([^\s<>"'=]++)\s*+=\s*+(?:"([^"]*+)"|'([^']*+)')/n
      COMMENT_START = "<!--".b.freeze #: String
      COMMENT_END = "-->".b.freeze #: String
      CDATA_START = "<![CDATA[".b.freeze #: String
      CDATA_END = "]]>".b.freeze #: String
      # Longer tags are not kept waiting for their end.
      MAX_TAG_BYTES = 1024 * 1024
      TEXT_ESCAPES = { "&" => "&amp;", "<" => "&lt;", ">" => "&gt;" }.freeze
      private_constant :TEXT_ESCAPES
      private_constant :HINTS, :TAG_RE, :WHOLE_TAG_RE, :ATTRIBUTE_RE, :COMMENT_START, :COMMENT_END, :CDATA_START, :CDATA_END, :MAX_TAG_BYTES

      # Returns +xml+, or its bytes in the plain spelling when it is written in another one.
      #: (String xml) -> String
      def self.of(xml)
        bytes = xml.b
        # The XML declaration is no element, and many writers put it in single quotes.
        from = bytes.start_with?("<?xml") ? bytes.byteindex("?>").to_i : 0
        from = bytes.byteindex("<", from) || from
        return xml unless bytes.byteindex("<!", from) || odd_tag?(bytes, from)

        markup = new
        plain = markup.push(bytes)
        (plain << markup.finish).force_encoding(xml.encoding)
      end

      # Whether one of the hints is in a tag. The search goes on at the next tag after one that is
      # in the text between two tags, so that each text is looked at once for each hint.
      #: (String bytes, Integer from) -> bool
      def self.odd_tag?(bytes, from)
        HINTS.any? do |hint|
          pos = from
          while pos && (found = bytes.byteindex(hint, pos))
            tag = bytes.byterindex("<", found)
            break true if tag && tag >= (bytes.byterindex(">", found) || 0)

            pos = bytes.byteindex("<", found)
          end
        end
      end

      # @rbs @rest: String
      # @rbs @inside: Symbol?

      #: () -> void
      def initialize
        @rest = "".b
        @inside = nil
      end

      # Returns the bytes of the part up to the end of +chunk+ that are not returned yet, except
      # those of a tag that goes on in the next chunk.
      #: (String chunk) -> String
      def push(chunk)
        data = @rest.empty? ? chunk.b : (@rest << chunk.b)
        @rest = "".b
        return hold_open_tag(data) unless @inside || data.include?("<!") || self.class.odd_tag?(data, 0)

        out = "".b
        pos = 0
        pos = @inside ? copy_section(data, pos, out) : copy_tags(data, pos, out) while pos < data.bytesize
        out
      end

      # Returns the bytes that push still holds at the end of the part.
      #: () -> String
      def finish
        raise ParseError, "Malformed XML: a #{@inside == :comment ? "comment" : "CDATA section"} is not closed" if @inside

        @rest
      end

      private

      # Keeps a tag at the end of +data+ that is not complete, and returns what is before it.
      #: (String data) -> String
      def hold_open_tag(data)
        start = data.byterindex("<")
        return data if start.nil? || data.byteindex(WHOLE_TAG_RE, start) == start
        raise ParseError, "Malformed XML: a tag exceeds #{MAX_TAG_BYTES} bytes" if data.bytesize - start > MAX_TAG_BYTES

        @rest = data.byteslice(start..) #: String
        data.byteslice(0, start) #: String
      end

      # Writes the tags and the text from +pos+ on up to the next comment or CDATA section.
      #: (String data, Integer pos, String out) -> Integer
      def copy_tags(data, pos, out)
        stop = data.byteindex("<!", pos) || data.bytesize
        stop = data.byteindex("<!", stop + 2) || data.bytesize while stop < data.bytesize && other_declaration?(data, stop)
        part = data.byteslice(pos, stop - pos) #: String
        if stop == data.bytesize
          part = hold_open_tag(part)
        else
          @inside = data.byteindex(COMMENT_START, stop) == stop ? :comment : :cdata
          stop += (@inside == :comment ? COMMENT_START : CDATA_START).bytesize
        end
        out << (self.class.odd_tag?(part, 0) ? part.gsub(TAG_RE) { plain_tag(it, ::Regexp.last_match(1).to_s, ::Regexp.last_match(2).to_s) } : part)
        stop
      end

      # Whether the "<!" at +pos+ starts neither a comment nor a CDATA section, nor the part of one
      # that ends with the data.
      #: (String data, Integer pos) -> bool
      def other_declaration?(data, pos)
        head = data.byteslice(pos, CDATA_START.bytesize) #: String
        !head.start_with?(COMMENT_START) && head != CDATA_START
      end

      # Skips a comment, or writes the text of a CDATA section, from +pos+ on.
      #: (String data, Integer pos, String out) -> Integer
      def copy_section(data, pos, out)
        mark = @inside == :comment ? COMMENT_END : CDATA_END
        found = data.byteindex(mark, pos)
        # The first bytes of the end may be the last ones of the data.
        stop = found || [data.bytesize - mark.bytesize + 1, pos].max
        out << data.byteslice(pos, stop - pos).to_s.gsub(/[&<>]/n, TEXT_ESCAPES) if @inside == :cdata
        if found
          @inside = nil
          return found + mark.bytesize
        end

        @rest = data.byteslice(stop..) #: String
        data.bytesize
      end

      #: (String tag, String name, String attributes) -> String
      def plain_tag(tag, name, attributes)
        return tag if attributes.empty? || !(tag.include?("'") || self.class.odd_tag?(tag, 0))

        written = attributes.scan(ATTRIBUTE_RE).map do |key, double_quoted, single_quoted|
          value = (double_quoted || single_quoted.to_s.gsub('"', "&quot;")).gsub(">", "&gt;")
          %( #{key}="#{value}")
        end
        "<#{name}#{written.join}#{"/" if attributes.end_with?("/")}>".b
      end
    end
  end
end
