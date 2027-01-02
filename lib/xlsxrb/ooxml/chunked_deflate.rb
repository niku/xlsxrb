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
    # Threads can compress chunks at the same time, since zlib gives the GVL up while it works. The output depends
    # on the level and the chunk size, and not on the number of threads. Without threads, the caller's thread
    # compresses each chunk. Only the thread that writes the file takes the output. A thread ends with its chunk, so
    # none waits for more work when the caller goes away. See
    # docs/adr/0074-a-file-is-compressed-in-threads-next-to-the-callers.md.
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
      # Where Linux tells how much CPU time the processes of a container may use.
      CGROUP_PATH = "/sys/fs/cgroup"
      private_constant :WINDOW_SIZE, :CGROUP_PATH

      class << self
        # Returns how many threads may compress next to the caller's when the caller does not say: the processors
        # that this process may use, at least 1, less one. A limit on the CPU time counts as the processors
        # whose time it is, rounded down.
        #: (?processors: Integer, ?cgroup: String?) -> Integer
        def default_threads(processors: processors_of_machine, cgroup: (CGROUP_PATH if RUBY_PLATFORM.include?("linux")))
          usable = [processors, (processors_of_quota(cgroup) if cgroup)].compact.min #: Integer
          [usable, 1].max - 1
        end

        private

        # Returns 1 if the number is not known.
        #: () -> Integer
        def processors_of_machine
          require "etc"
          Etc.nprocessors
        rescue ScriptError, StandardError # LoadError and NotImplementedError are ScriptErrors.
          1
        end

        # Returns nil without a limit, and if it cannot be read.
        #: (String cgroup) -> Integer?
        def processors_of_quota(cgroup)
          if File.exist?("#{cgroup}/cpu.max") # version 2 of cgroups
            quota, period = File.read("#{cgroup}/cpu.max").split
          else
            quota, period = %w[quota period].map { |name| File.read("#{cgroup}/cpu,cpuacct/cpu.cfs_#{name}_us") }
          end
          # Without a limit, the quota is "max" in version 2, which is no number, and -1 in version 1.
          time, whole = [quota, period].map { |text| Integer(text, 10) }
          time / whole if time.positive? && whole.positive?
        rescue StandardError
          nil
        end
      end

      # One part. The block takes its compressed bytes, in order.
      class Part
        #: (ChunkedDeflate owner) { (String) -> void } -> void
        def initialize(owner, &output)
          @owner = owner
          @output = output
          @chunk_size = owner.chunk_size
          @buffer = "".b
          @dictionary = nil #: String?
        end

        # Adds data to the part. It can compress a chunk, start a thread, and wait for one.
        #: (String data) -> void
        def write(data)
          place = 0
          while data.bytesize - place >= (room = @chunk_size - @buffer.bytesize)
            @buffer.append_as_bytes(data.byteslice(place, room))
            place += room
            full = @buffer
            @buffer = String.new(capacity: @chunk_size, encoding: Encoding::BINARY)
            dictionary = @dictionary
            # This copies the bytes. A slice would share the memory of the chunk and keep it.
            @dictionary = full.unpack1("@#{[full.bytesize - WINDOW_SIZE, 0].max}a*") #: String
            @owner.start(full, dictionary, @output)
          end
          @buffer.append_as_bytes(place.zero? ? data : data.byteslice(place, data.bytesize))
        end

        # Ends the part, whose last data the caller compresses while the threads work.
        #: () -> void
        def finish
          last = ZlibStream.deflate(@buffer, @owner.level, @dictionary)
          @buffer.clear
          @owner.drain
          @output.call(last)
        end

        # Gives up a part that is not ended. {ChunkedDeflate#close} waits for its threads.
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

      attr_reader :level #: Integer
      attr_reader :chunk_size #: Integer

      #: (Integer level, threads: Integer, ?chunk_size: Integer) -> void
      def initialize(level, threads:, chunk_size: CHUNK_SIZE)
        @level = level
        @limit = threads
        @chunk_size = chunk_size
        @pending = [] #: Array[[Thread, ^(String) -> void]]
      end

      # Begins a part, whose compressed bytes the block takes.
      #: () { (String) -> void } -> (Part | StoredPart)
      def part(&) = @level.zero? ? StoredPart.new(&) : Part.new(self, &)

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

      # Compresses a chunk in a thread, once fewer than the largest number of them are at work, or at once if no
      # thread can be made. The chunk is empty afterwards.
      #: (String chunk, String? dictionary, ^(String) -> void output) -> void
      def start(chunk, dictionary, output)
        take_oldest while @pending.any? && (@pending.size >= @limit || !@pending.first.first.alive?)
        if start_thread(chunk, dictionary, output)
          # The thread needs the GVL to begin, and would wait for the end of the time slice.
          Thread.pass
        else
          drain
          output.call(ZlibStream.segment(chunk, @level, dictionary))
          chunk.clear
        end
      end

      # Waits for all chunks and writes their output.
      #: () -> void
      def drain
        take_oldest while @pending.any?
      end

      # Waits for the threads that are left when a write is given up, and drops what they return.
      #: () -> void
      def close
        @pending.map(&:first).each(&:join)
        @pending.clear
      end

      private

      # Returns whether a thread has the chunk now. The system or the ThreadGroup of the caller can allow no more
      # threads, and WebAssembly allows none.
      #: (String chunk, String? dictionary, ^(String) -> void output) -> bool
      def start_thread(chunk, dictionary, output)
        return false if @limit.zero?

        # An interruption such as Timeout does not come between a thread and its place in the list, so that
        # {close} knows each of them.
        Thread.handle_interrupt(Object => :never) { @pending << [new_thread(chunk, dictionary), output] }
        true
      rescue ThreadError, NotImplementedError
        false
      end

      #: (String chunk, String? dictionary) -> Thread
      def new_thread(chunk, dictionary)
        level = @level
        # An error is returned and not raised, because Thread.abort_on_exception may be set.
        Thread.new do
          segment = ZlibStream.segment(chunk, level, dictionary)
          # The memory is given back now, and not when the garbage is collected.
          chunk.clear
          segment
        rescue StandardError, NoMemoryError => e
          e
        end
      end

      # Waits for the chunk that was given first and writes its output.
      #: () -> void
      def take_oldest
        thread, output = @pending.first #: [Thread, ^(String) -> void]
        segment = thread.value
        @pending.shift
        raise segment if segment.is_a?(Exception)
        # Someone else may have killed the thread.
        raise Error, "A thread that compresses the file was stopped" if segment.nil?

        output.call(segment)
      end
    end
  end
end
