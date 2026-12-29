# frozen_string_literal: true

# rbs_inline: enabled

require "stringio"
require "tempfile"
require "zlib"
require_relative "xml_builder"
require_relative "zlib_stream"

module Xlsxrb
  module Ooxml
    # The shared strings of a workbook that is streamed (xl/sharedStrings.xml). A text is compressed when
    # it arrives, and what is compressed goes to a temporary file once it is large, so the memory does not
    # grow with the number of texts. See docs/adr/0055-streamed-shared-strings-are-held-in-bounded-memory.md.
    #
    # @api private
    class SharedStringsWriter
      # Whether String#hash has the 62 or 63 bits of a 64-bit Ruby. In a 32-bit one, as in WebAssembly, it has 31.
      WIDE_HASH = (0...64).any? { |number| number.to_s.hash.bit_length > 48 }
      # How many bytes the texts that are held themselves may take. A Hash finds one of them sooner than its
      # fingerprint is made, so a workbook of few texts is written as fast as one that holds all of them.
      TEXTS_LIMIT = 2_097_152
      # The same without fingerprints.
      ONLY_TEXTS_LIMIT = 33_554_432
      # How many texts are known by their fingerprint. The table of a Hash with one more has twice the size.
      FINGERPRINTS_LIMIT = 1_048_576
      # How many rich texts are known by the object they are.
      OBJECTS_LIMIT = 256
      # How many bytes of compressed XML are held in memory before a temporary file takes them.
      MEMORY_LIMIT = 4_194_304
      # How many bytes of XML are compressed at a time.
      BUFFER_SIZE = 32_768
      CHECKSUM_MASK = 0xFFFF_FFFF
      START = StringIO.new.tap { |io| XmlBuilder.new(io).declaration.open_tag("sst", { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main" }) }.string.freeze
      private_constant :TEXTS_LIMIT, :ONLY_TEXTS_LIMIT, :FINGERPRINTS_LIMIT, :OBJECTS_LIMIT, :MEMORY_LIMIT, :BUFFER_SIZE, :CHECKSUM_MASK, :START

      # The texts and rich texts that are held themselves, with their places in the shared strings.
      attr_reader :texts #: Hash[String | Elements::RichText, Integer]

      # @param compression_level [Integer] The deflate compression level of the part.
      # @param temporary_file [Boolean] Whether a temporary file may hold the part. It stays in memory without one.
      # @param fingerprints [Boolean] Whether texts are known by their fingerprint once {#texts} is full.
      #: (?compression_level: Integer, ?temporary_file: bool, ?fingerprints: bool, ?texts_limit: Integer, ?fingerprints_limit: Integer, ?memory_limit: Integer) -> void
      def initialize(compression_level: DEFAULT_COMPRESSION_LEVEL, temporary_file: true, fingerprints: WIDE_HASH,
                     texts_limit: fingerprints ? TEXTS_LIMIT : ONLY_TEXTS_LIMIT, fingerprints_limit: FINGERPRINTS_LIMIT, memory_limit: MEMORY_LIMIT)
        @compression_level = compression_level
        @temporary_file = temporary_file
        @memory_limit = memory_limit
        @texts = {} #: Hash[String | Elements::RichText, Integer]
        @texts_room = texts_limit
        @fingerprints = {} #: Hash[Integer, Integer]
        @fingerprints_limit = fingerprints ? fingerprints_limit : 0
        @objects = {}.compare_by_identity #: Hash[Elements::RichText, Integer]
        @size = 0
        @buffer = String.new(START, encoding: Encoding::UTF_8, capacity: BUFFER_SIZE * 2)
        @deflater = nil #: Zlib::Deflate?
        @checksum = 0
        @uncompressed_size = 0
        @compressed_size = 0
        @memory = "".b
        @file = nil #: File?
      end

      # Returns whether there is no text.
      #: () -> bool
      def empty? = @size.zero?

      # Returns the place of a rich text that is known by itself. A Hash reads a rich text to its end for each
      # lookup, and every cell can have the same long one, so the last ones are known by the object they are.
      #: (Elements::RichText rich_text) -> Integer?
      def place_of_rich_text(rich_text)
        @objects[rich_text] || ((place = @texts[rich_text]) && keep_object(rich_text, place))
      end

      # Returns the place in the shared strings of a text that is not in {#texts}. The block appends the
      # +si+ element of a text that is not known to a String. A rich text is given next to its +si+ element.
      #
      # Two texts of an equal hash and an equal CRC-32 are the same text.
      #: (String text, ?Elements::RichText? rich_text) { (String) -> void } -> Integer
      def index(text, rich_text = nil)
        # An estimate of what the objects take next to the bytes of the text.
        cost = text.bytesize + (rich_text ? 1_024 : 100)
        held = cost <= @texts_room
        # While {#texts} has room there is no fingerprint to look for, except that of a long text.
        search = held ? @fingerprints.any? : @fingerprints_limit.positive?
        if search
          # A text can be equal to the element of a rich text.
          fingerprint = rich_text ? ~text.hash : text.hash
          checksum = Zlib.crc32(text)
          known = @fingerprints[fingerprint]
          if known && (known & CHECKSUM_MASK) == checksum
            place = known >> 32
            return rich_text ? keep_object(rich_text, place) : place
          end
        end

        yield @buffer
        place = @size
        @size += 1
        if held
          # The text as it is now, because the caller may fill the same String again.
          @texts[rich_text || (text.frozen? ? text : -text)] = place
          @texts_room -= cost
        elsif fingerprint && @fingerprints.size < @fingerprints_limit
          @fingerprints[fingerprint] = (place << 32) | checksum
        end
        keep_object(rich_text, place) if rich_text
        compress if @buffer.bytesize >= BUFFER_SIZE
        place
      end

      # Writes the part to an archive. No text can be added after it.
      #: (ZipWriter zip) -> void
      def write_to(zip)
        @buffer << "</sst>"
        compress
        keep(ZlibStream.finish(deflater))
        zip.copy_raw_entry("xl/sharedStrings.xml", @file || StringIO.new(@memory), data_offset: 0,
                                                                                   compressed_size: @compressed_size, uncompressed_size: @uncompressed_size, crc32: @checksum)
      end

      # Gives the memory and the temporary file back. The file has no name, so it is gone when it is closed,
      # or when the process ends without this.
      #: () -> void
      def close
        @file&.close
        @deflater&.close unless @deflater&.closed?
        @texts.clear
        @objects.clear
        @fingerprints.clear
        @memory.clear
      end

      private

      #: (Elements::RichText rich_text, Integer place) -> Integer
      def keep_object(rich_text, place)
        @objects.clear if @objects.size >= OBJECTS_LIMIT
        @objects[rich_text] = place
      end

      #: () -> Zlib::Deflate
      def deflater
        @deflater ||= Zlib::Deflate.new(@compression_level, -Zlib::MAX_WBITS)
      end

      #: () -> void
      def compress
        @checksum = Zlib.crc32(@buffer, @checksum)
        @uncompressed_size += @buffer.bytesize
        keep(ZlibStream.run(deflater, @buffer))
        @buffer.clear
      end

      # Holds bytes of the compressed part in the temporary file or in memory.
      #: (String bytes) -> void
      def keep(bytes)
        move_to_file if @temporary_file && @file.nil? && @memory.bytesize + bytes.bytesize > @memory_limit
        write_to_file(bytes) if @file
        @memory << bytes unless @file
        @compressed_size += bytes.bytesize
      end

      # Moves what is held in memory to a temporary file, if one can be made.
      #: () -> void
      def move_to_file
        file = Tempfile.create("xlsxrb", anonymous: true)
        file.binmode
        file.sync = true
        file.write(@memory)
        @file = file
        @memory = "".b
      rescue SystemCallError, IOError, ArgumentError, NotImplementedError
        # There is no directory for temporary files, or no room in it.
        @temporary_file = false
        file&.close
      end

      # Appends to the temporary file, or moves what it has back to memory if the disk is full.
      #: (String bytes) -> void
      def write_to_file(bytes)
        file = @file #: File
        file.write(bytes)
      rescue SystemCallError, IOError
        @temporary_file = false
        @memory = file.pread(@compressed_size, 0)
        @file = nil
        file.close
      end
    end
  end
end
