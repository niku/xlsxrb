# frozen_string_literal: true

# rbs_inline: enabled

require_relative "zlib_stream"

module Xlsxrb
  module Ooxml
    # Compresses the parts of one file. The data of a part is cut into chunks of a fixed size, each chunk is
    # deflated by a stream of its own, and the segments make one raw deflate stream when they are put one after the
    # other. A stream gets the data before its chunk as a dictionary, as far back as deflate can refer, so that
    # the cuts cost almost no size. See docs/adr/0073-a-large-part-is-compressed-in-pieces.md.
    #
    # The output depends on the level and the chunk size.
    #
    # Ruby gives the GVL up for each call of zlib, and a thread that wants it back waits up to a time slice,
    # 100 ms, for every other thread that has work to do. So zlib gets a chunk in one call.
    #
    # @api private
    class ChunkedDeflate
      # How many bytes of a part are compressed at a time.
      CHUNK_SIZE = 1_048_576
      # How far back deflate can refer.
      WINDOW_SIZE = 32_768
      private_constant :WINDOW_SIZE

      # One part. The block takes its compressed bytes, in order.
      class Part
        #: (Integer level, Integer chunk_size) { (String) -> void } -> void
        def initialize(level, chunk_size, &output)
          @level = level
          @output = output
          @chunk_size = chunk_size
          @buffer = "".b
          @dictionary = nil #: String?
        end

        # Adds data to the part, and compresses each chunk that is full.
        #: (String data) -> void
        def write(data)
          place = 0
          while data.bytesize - place >= (room = @chunk_size - @buffer.bytesize)
            @buffer.append_as_bytes(data.byteslice(place, room))
            place += room
            @output.call(ZlibStream.segment(@buffer, @level, @dictionary))
            # This copies the bytes. A slice would share the memory of the chunk and keep it.
            @dictionary = @buffer.unpack1("@#{[@buffer.bytesize - WINDOW_SIZE, 0].max}a*") #: String
            @buffer.clear
          end
          @buffer.append_as_bytes(place.zero? ? data : data.byteslice(place, data.bytesize))
        end

        # Ends the part.
        #: () -> void
        def finish
          @output.call(ZlibStream.deflate(@buffer, @level, @dictionary))
          @buffer.clear
        end

        # Gives up a part that is not ended.
        #: () -> void
        def close
          @buffer.clear
        end
      end

      # A part at level 0, which is not cut. zlib copies the data in less time than it takes to gather it, and what
      # it writes depends on the sizes of the pieces, so they stay as they are.
      class StoredPart
        #: () { (String) -> void } -> void
        def initialize(&output)
          @stream = Zlib::Deflate.new(0, -Zlib::MAX_WBITS)
          @output = output
        end

        #: (String data) -> void
        def write(data)
          @output.call(ZlibStream.run(@stream, data))
        end

        #: () -> void
        def finish
          @output.call(ZlibStream.finish(@stream))
          @stream.close
        end

        #: () -> void
        def close
          @stream.close unless @stream.closed?
        end
      end

      #: (Integer level, ?chunk_size: Integer) -> void
      def initialize(level, chunk_size: CHUNK_SIZE)
        @level = level
        @chunk_size = chunk_size
      end

      # Begins a part, whose compressed bytes the block takes.
      #: () { (String) -> void } -> (Part | StoredPart)
      def part(&) = @level.zero? ? StoredPart.new(&) : Part.new(@level, @chunk_size, &)

      # Returns data as a raw deflate stream.
      #: (String data) -> String
      def deflate(data)
        return ZlibStream.deflate(data, @level) if @level.zero? || data.bytesize < @chunk_size

        bytes = "".b
        part = part { |segment| bytes << segment }
        part.write(data)
        part.finish
        bytes
      end
    end
  end
end
