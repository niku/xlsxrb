# frozen_string_literal: true

# rbs_inline: enabled

require "zlib"

module Xlsxrb
  module Ooxml
    # Runs zlib streams in a process that receives signals. Ruby raises Zlib::BufError when a signal, such
    # as the one for the end of a child process, arrives while a stream works on its last input. The
    # stream is intact then: it has taken the input, and it holds the output that was not returned. In
    # Ruby 3.4 a stream that is ended can also return a part of its output without an error.
    #
    # @api private
    module ZlibStream
      # How often a stream is asked again to finish when it makes no progress, as at the end of a file that is cut off.
      ATTEMPTS = 10
      # The most room that is made for the output at once. A stream takes no larger number.
      MAX_ROOM = 1_073_741_824
      # The most input that a stream holds without having written it.
      HELD_INPUT = 131_072
      private_constant :ATTEMPTS, :MAX_ROOM, :HELD_INPUT

      # Compresses the data of one part, which arrives in pieces, and hands the output on in order.
      #
      # Ruby gives the GVL up for each call of zlib, and a thread that wants it back waits up to a time slice,
      # 100 ms, for every other thread that has work to do. A write made hundreds of such calls and took more
      # than a minute next to four busy threads. So the pieces are gathered, and zlib gets them together.
      class Part
        # How many bytes are gathered.
        BATCH_SIZE = 1_048_576

        #: (Integer level) { (String) -> void } -> void
        def initialize(level, &output)
          @stream = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
          # What level 0 writes depends on the sizes of the pieces, so they stay as they are.
          @stored = level.zero?
          @output = output
          @batch = "".b
        end

        # Adds data to the part.
        #: (String data) -> void
        def write(data)
          return @output.call(ZlibStream.run(@stream, data)) if @stored

          @batch.append_as_bytes(data)
          return if @batch.bytesize < BATCH_SIZE

          ZlibStream.make_room(@stream, @batch)
          @output.call(ZlibStream.run(@stream, @batch))
          @batch.clear
        end

        # Ends the part.
        #: () -> void
        def finish
          @output.call(ZlibStream.finish(@stream, @batch))
          @batch.clear
          @stream.close
        end

        # Gives up a part that is not ended.
        #: () -> void
        def close
          @stream.close unless @stream.closed?
        end
      end

      class << self
        # Gives +data+ to a stream and returns the output so far.
        #: (Zlib::Deflate | Zlib::Inflate stream, String data) -> String
        def run(stream, data)
          stream.is_a?(Zlib::Deflate) ? stream.deflate(data) : stream.inflate(data)
        rescue Zlib::BufError
          stream.flush_next_out || +"".b
        end

        # Makes room for all output that a stream can have once it is given +data+. A stream without it asks
        # for 16 KiB at a time, and needs the GVL each time.
        #: (Zlib::Deflate stream, String data) -> void
        def make_room(stream, data)
          size = data.bytesize + [stream.total_in, HELD_INPUT].min
          stream.avail_out = [size + (size >> 10) + 1024, MAX_ROOM].min
        end

        # Ends a stream and returns the rest of its output. A stream that deflates can be given its last +data+
        # in the same call.
        #
        # @raise [Zlib::BufError] If the input ends before the stream does.
        #: (Zlib::Deflate | Zlib::Inflate stream, ?String? data) -> String
        def finish(stream, data = nil)
          rest = +"".b
          place = nil
          attempts = 0
          loop do
            error = nil
            begin
              rest << (data && stream.is_a?(Zlib::Deflate) ? deflate_last(stream, data) : stream.finish)
            rescue Zlib::BufError => e
              error = e
              rest << stream.flush_next_out
            end
            data = nil
            return rest if stream.finished?

            attempts = place == (place = [stream.total_in, stream.total_out, rest.bytesize]) ? attempts + 1 : 0
            raise error || Zlib::BufError, "buffer error" if attempts >= ATTEMPTS
          end
        end

        # Returns +data+ as a raw deflate stream.
        #: (String data, Integer level) -> String
        def deflate(data, level)
          deflater = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
          # What level 0 writes depends on whether the data and the end are given together.
          level.zero? ? run(deflater, data) << finish(deflater) : finish(deflater, data)
        ensure
          deflater&.close
        end

        private

        #: (Zlib::Deflate stream, String data) -> String
        def deflate_last(stream, data)
          make_room(stream, data)
          stream.deflate(data, Zlib::FINISH)
        end
      end
    end
  end
end
