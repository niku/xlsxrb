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
      # The end of what a stream writes up to a full flush.
      FLUSHED = "\x00\x00\xFF\xFF".b.freeze
      private_constant :ATTEMPTS, :MAX_ROOM, :FLUSHED

      class << self
        # Gives +data+ to a stream and returns the output so far.
        #: (Zlib::Deflate | Zlib::Inflate stream, String data) -> String
        def run(stream, data)
          stream.is_a?(Zlib::Deflate) ? stream.deflate(data) : stream.inflate(data)
        rescue Zlib::BufError
          stream.flush_next_out || +"".b
        end

        # Makes room for all output that a new stream can have once it is given +data+. A stream without it asks
        # for 16 KiB at a time, and needs the GVL each time.
        #: (Zlib::Deflate stream, String data) -> void
        def make_room(stream, data)
          size = data.bytesize
          stream.avail_out = [size + (size >> 10) + 1024, MAX_ROOM].min
        end

        # Ends a stream and returns the rest of its output. A new stream that deflates can be given its whole +data+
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

        # Returns +data+ as a raw deflate stream, or as the last segment of one. It can refer to the +dictionary+,
        # the data that the segments before it end with.
        #: (String data, Integer level, ?String? dictionary) -> String
        def deflate(data, level, dictionary = nil)
          deflater = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
          deflater.set_dictionary(dictionary) if dictionary
          # What level 0 writes depends on whether the data and the end are given together.
          level.zero? ? run(deflater, data) << finish(deflater) : finish(deflater, data)
        ensure
          deflater&.close
        end

        # Returns +data+ as a segment of a raw deflate stream that another segment follows. It ends at a byte. The
        # +dictionary+ is the same as for {.deflate}, and the level is not 0.
        #: (String data, Integer level, ?String? dictionary) -> String
        def segment(data, level, dictionary = nil)
          deflater = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
          deflater.set_dictionary(dictionary) if dictionary
          make_room(deflater, data)
          flush(deflater, data)
        ensure
          # zlib warns of a stream that is closed before its end.
          deflater&.reset
          deflater&.close
        end

        private

        # Gives +data+ to a new stream, which has room for all its output, and returns the output up to a full
        # flush. That is one call of zlib, unless a signal interrupted it: then the stream has more, and it is asked
        # until it has none.
        #: (Zlib::Deflate deflater, String data) -> String
        def flush(deflater, data)
          # A dictionary counts as input.
          input = deflater.total_in + data.bytesize
          bytes = "".b
          calls = 0
          loop do
            interrupted = false
            part = begin
              deflater.deflate(data, Zlib::FULL_FLUSH)
            rescue Zlib::BufError
              interrupted = true
              deflater.flush_next_out || ""
            end
            return bytes if calls.positive? && part.empty?

            calls += 1
            bytes = calls == 1 ? part : bytes << part
            return bytes if !interrupted && deflater.total_in == input && bytes.end_with?(FLUSHED)

            data = ""
          end
        end

        #: (Zlib::Deflate stream, String data) -> String
        def deflate_last(stream, data)
          make_room(stream, data)
          stream.deflate(data, Zlib::FINISH)
        end
      end
    end
  end
end
