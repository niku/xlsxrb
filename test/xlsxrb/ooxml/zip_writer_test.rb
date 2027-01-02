# frozen_string_literal: true

require "test_helper"

# How the data of an archive reaches zlib and the output.
class ZipWriterTest < Test::Unit::TestCase
  Deflate = Xlsxrb::Ooxml::ChunkedDeflate
  LINES = Array.new(120_000) { |i| "<c r=\"A#{i}\"><v>#{(i * 7919) % 10_007}</v></c>" }.join.freeze
  NOISE = Random.new(1).bytes(1_500_000).freeze

  # An output that only has write.
  class Output
    attr_reader :bytes

    def initialize = @bytes = "".b

    def write(data)
      @bytes << data
      data.bytesize
    end
  end

  # An output that can be sought in, and counts the writes.
  class SeekableOutput < StringIO
    attr_reader :writes

    def write(...)
      @writes = @writes.to_i + 1
      super
    end
  end

  # Returns what the block raises, and how many threads are there more than before.
  def error_and_threads
    before = Thread.list
    yield
    [nil, 0]
  rescue StandardError => e
    [e, (Thread.list - before).size]
  end

  # Returns how often the block calls zlib, and its value.
  def zlib_calls
    calls = 0
    value = nil
    TracePoint.new(:c_call) { |call| calls += 1 if call.defined_class <= Zlib::ZStream && %i[deflate finish].include?(call.method_id) }.enable { value = yield }
    [calls, value]
  end

  def pieces(data, size) = (0...data.bytesize).step(size) { |place| yield data.byteslice(place, size) }

  test "a stored part has the bytes of one that gets each piece when it arrives" do
    [LINES, NOISE, "é" * 10, ""].product([33_000, 250_000]).each do |data, size|
      stream = Zlib::Deflate.new(0, -Zlib::MAX_WBITS)
      expected = "".b
      bytes = "".b
      part = Deflate.new(0, threads: 0).part { |output| bytes << output }
      pieces(data, size) do |piece|
        expected << stream.deflate(piece)
        part.write(piece)
      end
      part.finish
      assert_true((expected << stream.finish) == bytes, "#{data.bytesize} bytes in pieces of #{size}")
    ensure
      stream&.close
    end
  end

  test "zlib is called once for each MiB and for the end, whatever the data is" do
    [LINES, NOISE].each do |data|
      calls, = zlib_calls do
        part = Deflate.new(1, threads: 0).part { |_| nil }
        pieces(data, 100) { |piece| part.write(piece) }
        part.finish
      end
      assert_equal((data.bytesize / Deflate::CHUNK_SIZE) + 1, calls)
    end
    assert_equal(1, zlib_calls { Xlsxrb::Ooxml::ZlibStream.deflate(LINES, 6) }.first)
  end

  test "there is room for the output of a new stream, so that zlib does not ask for more" do
    room = Class.new(Zlib::Deflate) do
      attr_reader :rooms

      def avail_out=(size)
        (@rooms ||= []) << size
        super
      end
    end
    stream = room.new(0, -Zlib::MAX_WBITS)
    bytes = Xlsxrb::Ooxml::ZlibStream.finish(stream, NOISE)
    assert_operator(stream.rooms.first, :>, bytes.bytesize)
  end

  test "the last data of an interrupted stream is not lost" do
    interrupted = Class.new(Zlib::Deflate) do
      def deflate(...)
        @given = super
        raise Zlib::BufError
      end

      def flush_next_out = [@given, @given = "".b].first
    end
    bytes = Xlsxrb::Ooxml::ZlibStream.finish(interrupted.new(1, -Zlib::MAX_WBITS), LINES)
    assert_true(Xlsxrb::Ooxml::ZlibStream.deflate(LINES, 1) == bytes)
  end

  test "a sheet and the small parts of a workbook take few calls of zlib and one write" do
    rows = Array.new(4_000) { |i| Array.new(20) { |n| i * n } }
    output = SeekableOutput.new("".b)
    calls, = zlib_calls { Xlsxrb.write(output, compression_threads: 0) { |w| w.sheet("S") { |s| rows.each { |row| s.row(row) } } } }
    sheet = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string)) { |zip| zip.read_entry("xl/worksheets/sheet1.xml") }
    parts = Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string), &:entry_names).size
    assert_operator(sheet.bytesize, :>, 2 * Deflate::CHUNK_SIZE)
    assert_equal((sheet.bytesize / Deflate::CHUNK_SIZE) + parts, calls)
    assert_equal(1, output.writes)
  end

  test "the header of an entry is completed where it is held, and where it is written" do
    [NOISE[0, 1_000], NOISE * 2].each do |data|
      [["".b, "w+b"], ["in front".b, "a+b"]].each do |front, mode|
        output = StringIO.new(front.dup, mode)
        zip = Xlsxrb::Ooxml::ZipWriter.new(output, compression_threads: 0)
        %w[first second].each do |name|
          zip.start_entry(name)
          pieces(data, 100_000) { |piece| zip.write_data(piece) }
          zip.finish_entry
        end
        zip.close
        bytes = output.string.byteslice(front.bytesize..)
        assert_equal(zip.bytes_written, bytes.bytesize)
        first = Deflate.new(1, threads: 0).deflate(data)
        [0, 35 + first.bytesize].each { |place| assert_equal([Zlib.crc32(data), first.bytesize, data.bytesize], bytes.unpack("@#{place + 14}VVV")) }
        Xlsxrb::Ooxml::ZipReader.open(StringIO.new(bytes)) { |archive| %w[first second].each { |name| assert_true(archive.read_entry(name).b == data) } }
      end
    end
  end

  test "an output that cannot be sought in gets the start of an entry at once" do
    output = Output.new
    zip = Xlsxrb::Ooxml::ZipWriter.new(output, compression_threads: 0)
    zip.start_entry("part")
    assert_equal("PK\x03\x04".b, output.bytes[0, 4])
    zip.write_data(NOISE)
    assert_operator(output.bytes.bytesize, :>, Deflate::CHUNK_SIZE)
    zip.finish_entry
    zip.close
    assert_equal(zip.bytes_written, output.bytes.bytesize)
  end

  test "an entry that is not finished when a write is given up is not in the directory" do
    [0, 3].each do |threads|
      output = StringIO.new("".b)
      raised, threads_left = error_and_threads do
        Xlsxrb::Ooxml::ZipWriter.open(output, compression_threads: threads) do |zip|
          zip.add_entry("whole", "whole")
          zip.start_entry("half")
          zip.write_data(NOISE)
          raise ArgumentError, "the caller"
        end
      end
      assert_equal(["the caller", 0], [raised.message, threads_left])
      Xlsxrb::Ooxml::ZipReader.open(StringIO.new(output.string)) do |archive|
        assert_equal(%w[whole], archive.entry_names)
        assert_equal("whole", archive.read_entry("whole"))
      end
    end
  end

  test "bytes that the output did not take are not written again" do
    error = IOError.new("the disk is full")
    output = SeekableOutput.new("".b)
    output.define_singleton_method(:write) { |_| raise error }
    zip = Xlsxrb::Ooxml::ZipWriter.new(output)
    assert_same(error, assert_raise(IOError) { zip.add_binary_entry("part", NOISE) })
    output.singleton_class.remove_method(:write)
    zip.close
    assert_false(output.string.include?("PK\x03\x04".b))
  end
end
