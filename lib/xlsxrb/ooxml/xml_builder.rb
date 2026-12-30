# frozen_string_literal: true

# rbs_inline: enabled

module Xlsxrb
  module Ooxml
    # Streams well-formed XML to a writable IO without building a DOM.
    class XmlBuilder
      XML_HEADER = %(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n)
      PLAIN_XML_HEADER = %(<?xml version="1.0" encoding="UTF-8"?>)

      # Builds an XML string with a new {XmlBuilder}.
      #
      # @param declaration [Symbol, false, nil] `:standalone`, `:plain`, or falsy for none.
      # @return [String]
      #: (?declaration: (:standalone | :plain | false)?) { (XmlBuilder) -> void } -> String
      def self.build(declaration: nil)
        io = +""
        builder = new(io)
        builder.declaration(standalone: declaration == :standalone) if declaration
        yield builder
        io
      end

      ESCAPE_MAP = {
        "&" => "&amp;",
        "<" => "&lt;",
        ">" => "&gt;",
        '"' => "&quot;",
        "'" => "&apos;"
      }.freeze

      ESCAPE_RE = /[&<>"']/

      def initialize(io)
        @io = io
      end

      #: (?standalone: bool) -> self
      def declaration(standalone: true)
        @io << (standalone ? XML_HEADER : PLAIN_XML_HEADER)
        self
      end

      EMPTY_HASH = {}.freeze

      # Opens a tag, yields for children, then closes the tag.
      def tag(name, attrs = EMPTY_HASH, &block)
        if block
          open_tag(name, attrs)
          yield self
          close_tag(name)
        else
          empty_tag(name, attrs)
        end
        self
      end

      def open_tag(name, attrs = EMPTY_HASH)
        @io << "<"
        @io << name
        write_attrs(attrs) unless attrs.empty?
        @io << ">"
        self
      end

      def close_tag(name)
        @io << "</"
        @io << name
        @io << ">"
        self
      end

      def empty_tag(name, attrs = EMPTY_HASH)
        @io << "<"
        @io << name
        write_attrs(attrs) unless attrs.empty?
        @io << "/>"
        self
      end

      def text(content)
        @io << escape(content.to_s)
        self
      end

      # Writes an element containing escaped text content.
      #: (String name, untyped content, ?Hash[untyped, untyped] attrs) -> self
      def text_tag(name, content, attrs = EMPTY_HASH)
        open_tag(name, attrs)
        text(content)
        close_tag(name)
      end

      # Writes a point of a cache of a chart, which has one for each cell that the chart names.
      #: (Integer index, String text) -> self
      def chart_point(index, text)
        open_tag("c:pt", { idx: index })
        text_tag("c:v", text)
        close_tag("c:pt")
      end

      # Writes ST_Xstring-encoded and XML-escaped text content.
      #: (untyped content) -> self
      def xstring_text(content)
        str = content.to_s
        str = Utils.utf8_text(str) unless str.encoding.equal?(Encoding::UTF_8)
        @io << escape(self.class.encode_xstring(str))
        self
      end

      # Writes an element of ST_Xstring-encoded and XML-escaped text whose outer white space is kept.
      #: (String name, untyped content) -> self
      def xstring_tag(name, content)
        str = content.to_s
        open_tag(name, self.class.space_attrs(str))
        xstring_text(str)
        close_tag(name)
      end

      # Write raw XML string (for unmapped_data restoration).
      def raw(xml_string)
        @io << xml_string
        self
      end

      # Serialize an unmapped_data hash back to XML.
      def write_unmapped(node)
        return unless node.is_a?(Hash) && node[:tag]

        tag_name = node[:tag]
        attrs = node[:attrs] || {}
        children = node[:children] || []
        text_content = node[:text]

        if children.empty? && (text_content.nil? || text_content.empty?)
          empty_tag(tag_name, attrs)
        else
          open_tag(tag_name, attrs)
          text(text_content) if text_content && !text_content.empty?
          children.each { |child| write_unmapped(child) }
          close_tag(tag_name)
        end
      end

      def to_s
        @io.is_a?(StringIO) ? @io.string : @io.to_s
      end

      UNESCAPE_MAP = {
        "&amp;" => "&",
        "&lt;" => "<",
        "&gt;" => ">",
        "&quot;" => '"',
        "&apos;" => "'"
      }.freeze

      UNESCAPE_RE = /&(?:amp|lt|gt|quot|apos);/

      INVALID_XML_CHARS_RE = /[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/
      private_constant :INVALID_XML_CHARS_RE

      # Returns +text+, or raises when it has bytes that are no characters, which no part can hold.
      #
      # @raise [ArgumentError]
      # @api private
      #: (String text) -> String
      def self.valid_text!(text)
        return text if text.valid_encoding?

        raise ArgumentError, "The text #{text[0, 60].inspect} has bytes that are no characters in #{text.encoding}"
      end

      # Raises when +text+ has characters that XML 1.0 cannot hold, such as U+0001 and U+FFFE: a part
      # that contains one is not well-formed.
      #
      # @raise [ArgumentError]
      # @api private
      #: (String text) -> void
      def self.check_characters(text)
        Utils.reject_characters(text, INVALID_XML_CHARS_RE) if text.match?(INVALID_XML_CHARS_RE)
      end

      # Escapes XML special characters in a string. Text of another encoding is written as UTF-8.
      #
      # @param value [Object]
      # @return [String]
      # @raise [ArgumentError] If the text has characters that XML cannot hold.
      #: (untyped value) -> String
      def self.escape(value)
        str = valid_text!(Utils.utf8_text(value.to_s))
        check_characters(str)
        str.match?(ESCAPE_RE) ? str.gsub(ESCAPE_RE, ESCAPE_MAP) : str
      end

      # A tab or a line break of an attribute is read as a space unless it is written as a reference.
      ATTRIBUTE_SPACE_RE = /\r\n|[\t\r\n]/
      private_constant :ATTRIBUTE_SPACE_RE

      # Escapes the value of an attribute as {escape} does, and its tabs and line breaks.
      #
      # @param value [Object]
      # @return [String]
      #: (untyped value) -> String
      def self.escape_attribute(value)
        str = escape(value)
        if str.match?(ATTRIBUTE_SPACE_RE)
          str.gsub(ATTRIBUTE_SPACE_RE) { |space| space == "\t" ? "&#9;" : "&#10;" }
        else
          str
        end
      end

      # What an ASCII text must contain for encode_xstring or the escaping to change it. The writers
      # of cell text check for it first, as nearly no text has any of it.
      ASCII_TEXT_TO_ENCODE_RE = /[&<>"'\x00-\x08\x0B\x0C\x0E-\x1F]|_x/

      XSTRING_ENCODE_RE = /_(?=x\h{4}_)|[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/
      private_constant :XSTRING_ENCODE_RE

      # Encodes cell text as ISO/IEC 29500-1 ST_Xstring, the inverse of the _xHHHH_ part
      # of unescape: an underscore that starts an _xHHHH_ sequence becomes _x005F_, and a
      # character that XML 1.0 cannot hold, such as U+0001 or U+FFFE, becomes _xHHHH_.
      # Excel and unescape read the original text back. The value must be UTF-8.
      #
      # @param value [String]
      # @return [String]
      #: (String value) -> String
      def self.encode_xstring(value)
        return value unless valid_text!(value).match?(XSTRING_ENCODE_RE)

        # The underscore is U+005F, so the same format gives _x005F_.
        value.gsub(XSTRING_ENCODE_RE) { |char| format("_x%04X_", char.ord) }
      end

      # Excel drops the white space at the start and the end of a <t> element without this attribute.
      PRESERVE_SPACE_ATTRS = { "xml:space": "preserve" }.freeze
      TEXT_START_TAG = "<t>"
      SPACE_TEXT_START_TAG = '<t xml:space="preserve">'
      private_constant :PRESERVE_SPACE_ATTRS, :TEXT_START_TAG, :SPACE_TEXT_START_TAG

      # Whether a text starts or ends with white space of XML. It is called for each text of a cell, and
      # compares bytes as that takes less time than start_with? and end_with? with four arguments, and
      # getbyte takes less time with YJIT for an index from the start than for -1. The other bytes up to
      # 32 are control characters, for which the attribute makes no difference.
      #: (String text) -> bool
      def self.outer_space?(text)
        return false if text.empty?

        first = text.getbyte(0) #: Integer
        last = text.getbyte(text.bytesize - 1) #: Integer
        first <= 32 || last <= 32
      end

      # The attributes of the element that holds the text of a cell or a comment.
      #: (String text) -> Hash[untyped, untyped]
      def self.space_attrs(text)
        outer_space?(text) ? PRESERVE_SPACE_ATTRS : EMPTY_HASH
      end

      # The start tag of the <t> element that holds a text, for the writers that build their XML
      # without an XmlBuilder.
      #: (String text) -> String
      def self.text_start_tag(text)
        outer_space?(text) ? SPACE_TEXT_START_TAG : TEXT_START_TAG
      end

      ENTITY_RE = /&(?:amp|lt|gt|quot|apos|#(\d+)|#x([0-9a-fA-F]+));/
      XSTRING_RE = /_x([0-9A-Fa-f]{4})_/
      private_constant :ENTITY_RE, :XSTRING_RE

      # Unescapes predefined and numeric/hex XML entities, as well as
      # ISO/IEC 29500-1 ST_Xstring (_xHHHH_) control character sequences.
      # Each entity is decoded once: "&amp;lt;" is the text "&lt;", not "<".
      #
      # @param value [Object]
      # @return [String]
      #: (untyped value) -> String
      def self.unescape(value)
        str = value.to_s
        return str unless str.include?("&") || str.include?("_x")

        # Predefined and numeric entities in one pass, so that the output of one is not read
        # as the start of another.
        res = str.gsub(ENTITY_RE) do |match|
          dec = Regexp.last_match(1)
          hex = Regexp.last_match(2)
          next UNESCAPE_MAP.fetch(match) unless dec || hex

          (dec ? Integer(dec) : Integer(hex, 16)).chr(Encoding::UTF_8)
        rescue RangeError
          match
        end
        decode_xstring(res)
      end

      # Decodes the _xHHHH_ sequences of ISO/IEC 29500-1 ST_Xstring in a text whose entities are decoded.
      #
      # @param value [String]
      # @return [String]
      #: (String value) -> String
      def self.decode_xstring(value)
        value.gsub(XSTRING_RE) do |match|
          codepoint = Integer(Regexp.last_match(1), 16)
          codepoint.chr(Encoding::UTF_8)
        rescue RangeError
          match
        end
      end

      private

      def write_attrs(attrs)
        attrs.each do |k, v|
          next if v.nil?

          @io << " "
          @io << k.to_s
          @io << '="'
          @io << (v.is_a?(Integer) ? v.to_s : self.class.escape_attribute(v))
          @io << '"'
        end
      end

      def escape(value)
        self.class.escape(value)
      end
    end
  end
end
