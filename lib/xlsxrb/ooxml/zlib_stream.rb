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
      private_constant :ATTEMPTS

      class << self
        # Gives +data+ to a stream and returns the output so far.
        #: (Zlib::Deflate | Zlib::Inflate stream, String data) -> String
        def run(stream, data)
          stream.is_a?(Zlib::Deflate) ? stream.deflate(data) : stream.inflate(data)
        rescue Zlib::BufError
          stream.flush_next_out || +"".b
        end

        # Ends a stream and returns the rest of its output.
        #
        # @raise [Zlib::BufError] If the input ends before the stream does.
        #: (Zlib::Deflate | Zlib::Inflate stream) -> String
        def finish(stream)
          rest = +"".b
          place = nil
          attempts = 0
          loop do
            error = nil
            begin
              rest << stream.finish
            rescue Zlib::BufError => e
              error = e
              rest << stream.flush_next_out
            end
            return rest if stream.finished?

            attempts = place == (place = [stream.total_in, stream.total_out, rest.bytesize]) ? attempts + 1 : 0
            raise error || Zlib::BufError, "buffer error" if attempts >= ATTEMPTS
          end
        end

        # Returns +data+ as a raw deflate stream.
        #: (String data, Integer level) -> String
        def deflate(data, level)
          deflater = Zlib::Deflate.new(level, -Zlib::MAX_WBITS)
          run(deflater, data) << finish(deflater)
        ensure
          deflater&.close
        end
      end
    end
  end
end
